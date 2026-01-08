# CSV → Excel Konvertor

Program na konverziu CSV súborov do Excel formátu s mapovaním stĺpcov a filtrovaním riadkov.

## 🚀 Rýchle spustenie

### Automatické riešenie problému s openpyxl

Program **automaticky nainštaluje chýbajúce balíčky** pri spustení. Stačí spustiť:

```bash
py Main.py
```

alebo použite `run.bat`:

```bash
run.bat
```

## 📦 Manuálna inštalácia závislostí

Ak chcete nainštalovať závislosti manuálne pred prvým spustením:

### Windows (Batch)
```bash
setup.bat
```

### Windows (PowerShell)
```powershell
.\setup.ps1
```

### Manuálne cez pip
```bash
py -m pip install -r requirements.txt
```

## 📋 Požiadavky

- Python 3.8 alebo novší
- Balíčky: `pandas`, `openpyxl` (nainštalujú sa automaticky)

## 💡 Ako to funguje

1. **Automatická inštalácia**: Pri spustení program automaticky skontroluje a nainštaluje chýbajúce balíčky (`pandas`, `openpyxl`)
2. **Ak inštalácia zlyhá**: Program vypíše presné inštrukcie, ako nainštalovať balíčky manuálne

## 🔧 Riešenie problémov

### Problém: "openpyxl nie je nainštalovaný"

**Riešenie 1 (Odporúčané)**: Program to rieši automaticky - stačí ho spustiť znova.

**Riešenie 2**: Spustite setup skript:
```bash
setup.bat
```

**Riešenie 3**: Manuálna inštalácia:
```bash
py -m pip install openpyxl pandas
```

### Problém: "Python nie je v PATH"

1. Nainštalujte Python z [python.org](https://www.python.org/downloads/)
2. Pri inštalácii zaškrtnite "Add Python to PATH"
3. Alebo použite `py` launcher (súčasť Windows)

## 📝 Použitie

### GUI režim (bez argumentov)
```bash
py Main.py
```

### CLI režim (s argumentmi)
```bash
py Main.py input.csv output.xlsx
```

## 📄 Licencia

Vlastné použitie.


















