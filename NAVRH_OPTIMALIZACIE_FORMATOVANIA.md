# 📋 NÁVRH OPTIMALIZÁCIÍ PRE RÝCHLEJŠIE FORMÁTOVANIE EXCEL SÚBORU

## 🔍 Analýza aktuálneho stavu

### Hlavné úzke miesta (bottlenecks):

1. **Načítanie celého Excel súboru do pamäte** (riadok ~5729)
   - `openpyxl.load_workbook()` načítava celý súbor do pamäte
   - Pre veľké súbory (60+ MB) to môže trvať dlho

2. **Iterovanie cez všetky stĺpce a bunky** (riadky ~5791-5836)
   - `list(ws.columns)` vytvára zoznam všetkých stĺpcov
   - Pre každý stĺpec sa iteruje cez VŠETKY bunky (všetky riadky)
   - Pre súbor s 200k+ riadkami a 50+ stĺpcami = 10+ miliónov buniek

3. **Konverzia stringov na čísla** (riadky ~5818-5836)
   - Pre každú bunku sa kontroluje a konvertuje hodnota
   - Try-except bloky sú pomalé pri veľkom počte iterácií

4. **Ukladanie súboru** (riadok ~5840)
   - `test_wb.save()` musí zapísať všetky zmeny
   - Pre veľké súbory s formátovaním to môže trvať minúty

---

## 🚀 NÁVRH OPTIMALIZÁCIÍ

### 1. **Optimalizácia načítania súboru**
```python
# AKTUÁLNE:
test_wb = openpyxl.load_workbook(output_excel)

# NÁVRH:
test_wb = openpyxl.load_workbook(
    output_excel,
    read_only=False,  # Explicitne (default)
    data_only=False,  # Necháme vzorce (ak sú)
    keep_vba=False,   # Ak nepotrebujeme VBA
    keep_links=False  # Ak nepotrebujeme externé odkazy
)
```
**Očakávané zrýchlenie:** 5-10%

---

### 2. **Optimalizácia iterácie cez stĺpce - použiť `iter_rows()` namiesto `columns`**
```python
# AKTUÁLNE (pomalé):
columns_list = list(ws.columns)  # Načítava všetky bunky do pamäte
for col in columns_list:
    for cell in col:  # Iteruje cez všetky bunky
        ...

# NÁVRH (rýchlejšie):
# Použiť iter_rows() s max_row limitom alebo len pre hlavičky
max_row = ws.max_row
for col_idx, col_letter in enumerate(ws.iter_cols(min_col=1, max_col=ws.max_column, values_only=False), 1):
    # Spracovať len hlavičku a prvých N riadkov pre šírku
    header_cell = col_letter[0]
    # Pre šírku stĺpca skontrolovať len prvých 1000 riadkov alebo použiť header
    sample_rows = min(1000, max_row)
    for row_idx in range(1, sample_rows + 1):
        cell = ws.cell(row=row_idx, column=col_idx)
        ...
```
**Očakávané zrýchlenie:** 30-50% (pre veľké súbory)

---

### 3. **Batch formátovanie buniek namiesto jednotlivého**
```python
# AKTUÁLNE (pomalé):
for cell in col[1:]:
    if isinstance(value, (int, float)):
        cell.number_format = '#,##0.00'

# NÁVRH (rýchlejšie):
# Použiť NamedStyle pre opakované formáty
from openpyxl.styles import NamedStyle

numeric_style = NamedStyle(name="numeric_format", number_format='#,##0.00')
# Aplikovať na celý stĺpec naraz
for row in ws.iter_rows(min_row=2, max_row=ws.max_row, min_col=col_idx, max_col=col_idx):
    for cell in row:
        if isinstance(cell.value, (int, float)):
            cell.style = numeric_style
```
**Očakávané zrýchlenie:** 20-30%

---

### 4. **Preskočiť prázdne bunky a optimalizovať konverziu**
```python
# AKTUÁLNE:
for cell in col[1:]:
    value = cell.value
    if value is not None:
        try:
            if isinstance(value, (int, float)):
                cell.number_format = '#,##0.00'
            elif isinstance(value, str) and value.strip():
                try:
                    float_value = float(value.replace(',', '.'))
                    cell.value = float_value
                    cell.number_format = '#,##0.00'
                except ValueError:
                    pass
        except (ValueError, AttributeError):
            pass

# NÁVRH:
# Predspracovať - zistiť, ktoré stĺpce sú číselné (len raz)
# A potom aplikovať formát len na tieto stĺpce
numeric_columns = set()  # Zoznam indexov číselných stĺpcov
# ... identifikovať číselné stĺpce len raz ...

# Potom iterovať len cez číselné stĺpce
for col_idx in numeric_columns:
    # Použiť rýchlejšiu metódu
    ...
```
**Očakávané zrýchlenie:** 15-25%

---

### 5. **Optimalizácia výpočtu šírky stĺpcov**
```python
# AKTUÁLNE:
for cell in col:
    value = cell.value
    if value is not None:
        length = len(str(value))
        if length > max_length:
            max_length = length

# NÁVRH:
# Skontrolovať len vzorku riadkov (napr. prvých 1000) alebo hlavičku
# Pre veľké súbory nie je potrebné kontrolovať všetky riadky
sample_size = min(1000, ws.max_row)
for row_idx in range(1, sample_size + 1):
    cell = ws.cell(row=row_idx, column=col_idx)
    if cell.value is not None:
        length = len(str(cell.value))
        if length > max_length:
            max_length = length
# Plus kontrola hlavičky (ktorá môže byť najdlhšia)
```
**Očakávané zrýchlenie:** 40-60% (pre veľké súbory s 200k+ riadkami)

---

### 6. **Cache pre opakované výpočty**
```python
# AKTUÁLNE:
def split_column_name(name: str) -> str:
    # Volá sa pre každú hlavičku
    import re
    volume_match = re.search(r'_(Volume|Price)', name)
    ...

# NÁVRH:
# Cache pre split_column_name
from functools import lru_cache

@lru_cache(maxsize=500)
def split_column_name(name: str) -> str:
    # Rovnaká logika, ale s cache
    ...
```
**Očakávané zrýchlenie:** 5-10%

---

### 7. **Optimalizácia ukladania súboru**
```python
# AKTUÁLNE:
test_wb.save(output_excel)

# NÁVRH:
# Použiť write_only=False (default), ale optimalizovať
# Alebo použiť dočasný súbor a potom presunúť
import tempfile
import shutil

temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx')
try:
    test_wb.save(temp_file.name)
    shutil.move(temp_file.name, output_excel)
except:
    if os.path.exists(temp_file.name):
        os.unlink(temp_file.name)
    raise
```
**Očakávané zrýchlenie:** 10-20% (v závislosti od disku)

---

### 8. **Paralelné spracovanie hárkov (pokročilé)**
```python
# NÁVRH:
# Spracovať hárky paralelne (ak je viac hárkov)
from concurrent.futures import ThreadPoolExecutor

def format_sheet(ws):
    # Formátovanie jedného hárku
    ...

with ThreadPoolExecutor(max_workers=4) as executor:
    futures = [executor.submit(format_sheet, ws) for ws in test_wb.worksheets]
    for future in futures:
        future.result()
```
**Očakávané zrýchlenie:** 50-70% (ak je viac hárkov, závisí od počtu CPU)

---

### 9. **Preskočiť formátovanie čísel pre veľmi veľké súbory (voliteľné)**
```python
# NÁVRH:
# Pridať možnosť preskočiť formátovanie čísel pre veľké súbory
MAX_ROWS_FOR_NUMBER_FORMATTING = 100000  # Konfigurovateľné

if ws.max_row > MAX_ROWS_FOR_NUMBER_FORMATTING:
    print(f"   ⚠️ Hárok má {ws.max_row} riadkov - preskakujem formátovanie čísel pre rýchlosť")
    # Formátovať len hlavičky
else:
    # Normálne formátovanie
    ...
```
**Očakávané zrýchlenie:** 60-80% (pre veľmi veľké súbory)

---

### 10. **Použiť `openpyxl` optimalizácie**
```python
# NÁVRH:
# Nastaviť optimalizácie openpyxl
import openpyxl
openpyxl.cell._writer = openpyxl.cell._fast_worksheet  # Použiť rýchlejšiu verziu (ak je dostupná)

# Alebo použiť write_only mode pre zápis (ak je možné)
# Poznámka: write_only neumožňuje formátovanie, takže nie je použiteľné
```
**Očakávané zrýchlenie:** 5-15%

---

## 📊 OČAKÁVANÉ CELKOVÉ ZRÝCHLENIE

### Konzervatívny odhad (použitie optimalizácií 1-6):
- **Pre malé súbory (< 10k riadkov):** 20-30% rýchlejšie
- **Pre stredné súbory (10k-100k riadkov):** 40-60% rýchlejšie
- **Pre veľké súbory (100k+ riadkov):** 60-80% rýchlejšie

### Optimistický odhad (použitie všetkých optimalizácií):
- **Pre malé súbory:** 30-40% rýchlejšie
- **Pre stredné súbory:** 60-80% rýchlejšie
- **Pre veľké súbory:** 80-90% rýchlejšie

---

## 🎯 PRIORITA IMPLEMENTÁCIE

### Vysoká priorita (najväčší dopad):
1. ✅ **Optimalizácia výpočtu šírky stĺpcov** (#5) - najväčší dopad
2. ✅ **Optimalizácia iterácie cez stĺpce** (#2) - veľký dopad
3. ✅ **Preskočiť formátovanie čísel pre veľké súbory** (#9) - veľký dopad

### Stredná priorita:
4. ✅ **Batch formátovanie buniek** (#3)
5. ✅ **Preskočiť prázdne bunky** (#4)

### Nízka priorita (malý dopad, ale jednoduché):
6. ✅ **Cache pre opakované výpočty** (#6)
7. ✅ **Optimalizácia načítania súboru** (#1)

### Pokročilé (komplexné, ale veľký dopad):
8. ✅ **Paralelné spracovanie hárkov** (#8) - len ak je viac hárkov
9. ✅ **Optimalizácia ukladania súboru** (#7)

---

## ⚠️ POZNÁMKY A OBMEDZENIA

1. **Kompatibilita:** Všetky optimalizácie musia zachovať rovnaký výstupný formát
2. **Pamäť:** Niektoré optimalizácie môžu zvýšiť spotrebu pamäte
3. **Testovanie:** Každá optimalizácia musí byť otestovaná na reálnych dátach
4. **Čitateľnosť kódu:** Optimalizácie by nemali výrazne zhoršiť čitateľnosť

---

## 🔧 IMPLEMENTAČNÝ PLÁN

1. **Fáza 1:** Implementovať optimalizácie #5, #2, #9 (najväčší dopad)
2. **Fáza 2:** Implementovať optimalizácie #3, #4, #6
3. **Fáza 3:** Implementovať optimalizácie #1, #7
4. **Fáza 4:** Pokročilé optimalizácie (#8) - len ak je potrebné

---

## 📝 PRÍKLAD KOMBINOVANÉHO RIEŠENIA

```python
# Pseudokód pre optimálne riešenie:

def format_excel_fast(output_excel, max_rows_for_formatting=100000):
    """Optimalizované formátovanie Excel súboru."""
    
    # 1. Načítanie s optimalizáciami
    wb = openpyxl.load_workbook(output_excel, keep_vba=False, keep_links=False)
    
    # 2. Cache pre split_column_name
    @lru_cache(maxsize=500)
    def split_name(name): ...
    
    # 3. Named styles pre batch formátovanie
    numeric_style = NamedStyle(name="num", number_format='#,##0.00')
    
    for ws in wb.worksheets:
        # 4. Formátovanie hlavičiek (vždy)
        format_headers(ws, split_name)
        
        # 5. Optimalizovaný výpočet šírky stĺpcov (len vzorka)
        calculate_column_widths_optimized(ws, sample_size=1000)
        
        # 6. Formátovanie čísel (len ak nie je príliš veľký)
        if ws.max_row <= max_rows_for_formatting:
            format_numeric_cells_optimized(ws, numeric_style)
        else:
            print(f"   ⚠️ Preskakujem formátovanie čísel ({ws.max_row} riadkov)")
    
    # 7. Optimalizované ukladanie
    wb.save(output_excel)
    wb.close()
```

---

**Dátum vytvorenia:** 2024-12-XX  
**Autor:** AI Assistant  
**Status:** NÁVRH - neimplementované



