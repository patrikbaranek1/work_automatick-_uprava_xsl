from __future__ import annotations

import argparse
import importlib
import site
import subprocess
import sys
from pathlib import Path
from typing import Dict, Iterable, List, Mapping, MutableMapping, Sequence


def install_package(package_name: str) -> bool:
    """Automaticky nainštaluje Python balíček pomocou pip."""
    print(f"📦 Pokúšam sa nainštalovať {package_name}...")
    try:
        # Použijeme sys.executable aby sme inštalovali do správneho prostredia
        result = subprocess.run(
            [sys.executable, "-m", "pip", "install", package_name],
            capture_output=True,
            text=True,
            check=True
        )
        print(f"✅ {package_name} bol úspešne nainštalovaný!")
        return True
    except subprocess.CalledProcessError as e:
        print(f"❌ CHYBA pri inštalácii {package_name}:")
        if e.stderr:
            print(f"   {e.stderr}")
        if e.stdout:
            print(f"   {e.stdout}")
        return False
    except Exception as e:
        print(f"❌ Neočakávaná chyba pri inštalácii {package_name}: {e}")
        return False


def ensure_package(package_name: str, import_name: str | None = None) -> None:
    """Zabezpečí, že balíček je nainštalovaný. Ak nie je, pokúsi sa ho nainštalovať."""
    if import_name is None:
        import_name = package_name
    
    # Skúsime import
    try:
        importlib.import_module(import_name)
        return
    except ImportError:
        pass
    
    # Ak import zlyhal, nainštalujeme balíček
    print(f"⚠️  {package_name} nie je nainštalovaný!")
    if install_package(package_name):
        # Po inštalácii vymažeme cache
        if import_name in sys.modules:
            del sys.modules[import_name]
        
        # Aktualizujeme sys.path - zistíme kde pip inštaluje balíčky
        try:
            result = subprocess.run(
                [sys.executable, "-m", "pip", "show", package_name],
                capture_output=True,
                text=True,
                check=True
            )
            # Extrahujeme Location z výstupu
            for line in result.stdout.split('\n'):
                if line.startswith('Location:'):
                    location = line.split(':', 1)[1].strip()
                    if location not in sys.path:
                        sys.path.insert(0, location)
                        # Pridáme aj do site-packages
                        site.addsitedir(location)
                    break
        except Exception:
            pass  # Ak sa nepodarí zistiť location, pokračujeme
        
        # Aktualizujeme site-packages
        try:
            site.main()
        except Exception:
            pass
        
        # Skúsime import viackrát (niekedy trvá chvíľu kým sa aktualizuje cache)
        import time
        for attempt in range(3):
            try:
                importlib.import_module(import_name)
                print(f"✅ {package_name} je teraz dostupný!")
                return
            except ImportError:
                if attempt < 2:
                    time.sleep(0.1)  # Krátke oneskorenie
                    continue
                else:
                    # Posledný pokus - vymažeme všetky súvisiace moduly z cache
                    modules_to_remove = [m for m in sys.modules.keys() if m.startswith(import_name)]
                    for m in modules_to_remove:
                        del sys.modules[m]
                    try:
                        importlib.import_module(import_name)
                        print(f"✅ {package_name} je teraz dostupný!")
                        return
                    except ImportError as e:
                        print(f"❌ {package_name} bol nainštalovaný, ale stále sa nedá importovať.")
                        print(f"   Chyba: {e}")
                        print(f"📦 Skúste manuálne: {sys.executable} -m pip install {package_name}")
                        print(f"📦 Alebo reštartujte Python interpretor")
                        sys.exit(1)
    else:
        print(f"❌ Nepodarilo sa nainštalovať {package_name}.")
        print(f"📦 Skúste manuálne: {sys.executable} -m pip install {package_name}")
        sys.exit(1)


# Automatická inštalácia chýbajúcich balíčkov
ensure_package("pandas")
ensure_package("openpyxl")

# Import po zabezpečení inštalácie
import pandas as pd
import openpyxl

# 🔹 NOVÉ IMPORTY PRE GUI
try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, END
except ImportError:
    tk = None
    END = None  # type: ignore
    print("⚠️  Tkinter nie je dostupný - GUI nebude fungovať")


# ============================================================================
# KONFIGURÁCIA – STĹPCE A RIADKY
# ============================================================================

# Mapovanie názvov stĺpcov z CSV → "naše" názvy
COLUMN_MAPPING: Mapping[str, Sequence[str]] = {
    # Čas – ISP(UTC) stĺpec
    "Čas": ["isp(utc)", "isp"],
    
    # AreaCode – druhý stĺpec vo výstupe
    "AreaCode": ["areacode", "area code"],
    
    # ResolutionCode – tretí stĺpec vo výstupe
    "ResolutionCode": ["resolutioncode", "resolution code", "resolution"],
    
    # Volume(MW) – pre výpočet aFRR-_down_Volume(MW)
    "Volume(MW)": ["volume(mw)", "volume", "volume (mw)", "volume_mw"],
    
    # Price(MW/ISP) – pre výpočet aFRR-_down_Price(MW/ISP)
    "Price(MW/ISP)": ["price(mw/isp)", "price", "price (mw/isp)", "price_mw_isp", "price_mw/isp"],
    
    # PRIDAJ TU ĎALŠIE STĹPCE, KTORÉ CHCEŠ MAPOVAŤ
}

# Poradie stĺpcov vo výstupe – 1. Čas, 2. AreaCode, ...
OUTPUT_COLUMNS: List[str] = [
    "Čas",
    "AreaCode",
    "ResolutionCode",
    "aFRR+_up_Volume(MW)",
    "aFRR+_up_Price(MW/ISP)",
    "aFRR-_down_Volume(MW)",
    "aFRR-_down_Price(MW/ISP)",
    "mFRR+_down_Volume(MW)_Specific",
    "mFRR+_down_Price(MW/ISP)_Specific",
    # PRIDAJ TU ĎALŠIE STĹPCE V PORADÍ, AKO ICH CHCEŠ VO VÝSTUPE
]

# Ktoré "logické" polia používame na filtrovanie riadkov
FIELD_COLUMN_CANDIDATES: Mapping[str, Sequence[str]] = {
    "AreaCode": ["areacode", "area code"],
    "AreaMapCode": ["areamapcode", "area map code", "area"],
    "ReserveType": ["reserve type", "reservetype", "reserve_type"],
    "TimeHorizon": ["timehorizon", "time horizon", "time_horizon"],
    "Direction": ["direction"],
    "TypeOfProduct": ["typeofproduct", "type of product", "type_of_product", "product type"],
    "ReserveSource": ["reservesource", "reserve source", "reserve_source"],
}

ROW_VALUE_MAPPING: Mapping[str, Mapping[str, Sequence[str]]] = {
    "AreaCode": {
        "10YCZ-CEPS-----N": ["10ycz-ceps-----n"],
    },
    "AreaMapCode": {
        "CZ": ["cz", "cze"],
        "SK": ["sk", "svk"],
        "PL": ["pl", "pol"],
    },
    "ReserveType": {
        "aFRR": ["afrr", "a frr", "automatic frr", "automatic frequency restoration reserve (afrr)"],
        "mFRR": ["mfrr", "m frr", "manual frr"],
    },
    "TimeHorizon": {
        "Daily": ["daily"],
    },
    "Direction": {
        "Down": ["down"],
        "Up": ["up"],
    },
    "TypeOfProduct": {
        "Specific": ["specific"],
    },
    "ReserveSource": {
        "Mixed": ["mixed"],
    },
    "ReserveType": {
        "aFRR": ["afrr", "a frr", "automatic frr", "automatic frequency restoration reserve (afrr)"],
        "mFRR": ["mfrr", "m frr", "manual frr", "manual frequency restoration reserve (mfrr)"],
    },
}

ROW_RULES: Mapping[str, Mapping[str, Sequence[str]]] = {
    "CZ_AreaCode": {
        "AreaCode": ["10YCZ-CEPS-----N"],
    },
    # PRIDAJ TU ĎALŠIE PRAVIDLÁ PRE ĎALŠIE HÁRKY
}


# ============================================================================
# POMOCNÉ FUNKCIE
# ============================================================================

def _normalize(text: str) -> str:
    """Zjednotenie textu na porovnávanie – case-insensitive, bez extra medzier."""
    return " ".join(text.strip().lower().split())


def _build_reverse_lookup(mapping: Mapping[str, Sequence[str]]) -> Dict[str, str]:
    print("👉 Budujem reverse lookup tabuľku pre stĺpce…")
    reverse: Dict[str, str] = {}
    for target, candidates in mapping.items():
        reverse[_normalize(target)] = target
        for candidate in candidates:
            reverse[_normalize(candidate)] = target
    print(f"✅ Reverse lookup hotový ({len(reverse)} názvov)")
    return reverse


REVERSE_LOOKUP = _build_reverse_lookup(COLUMN_MAPPING)


def map_columns(source_columns: Iterable[str]) -> MutableMapping[str, str]:
    """Namapuje názvy stĺpcov z CSV na naše štandardné názvy."""
    print("👉 Začínam mapovanie stĺpcov…")
    mapping: MutableMapping[str, str] = {}

    for column in source_columns:
        normalized = _normalize(column)

        if normalized in REVERSE_LOOKUP:
            target = REVERSE_LOOKUP[normalized]
            mapping[column] = target
            print(f"   ✅ '{column}' → '{target}'")
        else:
            print(f"   ⚠️  '{column}' → IGNOROVANÝ (nezmapovaný) stĺpec")

    print(f"✅ Namapovaných stĺpcov: {len(mapping)}")
    return mapping


def find_column(df: pd.DataFrame, candidates: Sequence[str]) -> str:
    """Nájde stĺpec v df podľa zoznamu kandidátskych názvov (case-insensitive)."""
    wanted = {_normalize(c) for c in candidates}
    for col in df.columns:
        if _normalize(col) in wanted:
            return col
    raise ValueError(f"Nenašiel sa žiadny zo stĺpcov: {candidates}")


def get_field_column(df: pd.DataFrame, field: str) -> str:
    """Pre logické pole (napr. 'AreaMapCode') nájde skutočný stĺpec v CSV."""
    if field not in FIELD_COLUMN_CANDIDATES:
        raise ValueError(f"Pre field '{field}' nemáme definované kandidátske stĺpce.")
    candidates = FIELD_COLUMN_CANDIDATES[field]
    col = find_column(df, candidates)
    print(f"   🔎 Field '{field}' používam stĺpec '{col}'")
    return col


def expand_allowed_values(field: str, logical_values: Sequence[str]) -> List[str]:
    """Zo zoznamu logických hodnôt (napr. ['CZ', 'SK']) spraví zoznam
    všetkých možných textových hodnôt z CSV (podľa ROW_VALUE_MAPPING)."""
    result: List[str] = []
    mapping_for_field = ROW_VALUE_MAPPING.get(field, {})

    for logical in logical_values:
        candidates = mapping_for_field.get(logical, [])
        if candidates:
            result.extend(candidates)
        else:
            result.append(logical)

    return [_normalize(v) for v in result]


def filter_df_for_rule(df: pd.DataFrame, sheet_name: str, rule: Mapping[str, Sequence[str]]) -> pd.DataFrame:
    """Vyfiltruje riadky pre konkrétny hárok podľa ROW_RULES."""
    print("\n" + "-" * 60)
    print(f"➡️ Spracovávam hárok: {sheet_name}")
    print(f"   Podmienky: {rule}")

    mask = pd.Series(True, index=df.index)

    for field, logical_values in rule.items():
        col = get_field_column(df, field)
        allowed_norm_values = set(expand_allowed_values(field, logical_values))
        col_norm = df[col].astype(str).map(_normalize)
        field_mask = col_norm.isin(allowed_norm_values)

        before = int(mask.sum())
        mask &= field_mask
        after = int(mask.sum())

        print(f"   🔹 Field '{field}': povolené {logical_values} → {after} riadkov (pôvodne {before})")

    filtered = df[mask]
    print(f"   ✅ Výsledok pre '{sheet_name}': {len(filtered)} riadkov")
    return filtered


# ============================================================================
# HLAVNÁ LOGIKA
# ============================================================================

def calculate_afrr_volume(df: pd.DataFrame) -> pd.Series:
    """Vypočíta stĺpec 'aFRR-_down_Volume(MW)' na základe podmienok:
    - TimeHorizon = 'Daily'
    - ReserveType = 'Automatic Frequency Restoration Reserve (aFRR)'
    - Direction = 'Down'
    Pre riadky, ktoré spĺňajú podmienky, použije hodnotu z Volume(MW), inak NA.
    """
    print("   🔹 Vypočítavam stĺpec 'aFRR-_down_Volume(MW)'...")
    
    # Nájdeme potrebné stĺpce
    try:
        timehorizon_col = find_column(df, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
        reservetype_col = find_column(df, FIELD_COLUMN_CANDIDATES["ReserveType"])
        direction_col = find_column(df, FIELD_COLUMN_CANDIDATES["Direction"])
        volume_col = find_column(df, COLUMN_MAPPING["Volume(MW)"])
        # Skúsime nájsť aj časový stĺpec pre diagnostiku
        try:
            time_col = find_column(df, COLUMN_MAPPING["Čas"])
        except ValueError:
            time_col = None
    except ValueError as e:
        print(f"   ❌ CHYBA: Niektorý zo stĺpcov sa nenašiel: {e}")
        print(f"   ⚠️  Vytváram prázdny stĺpec 'aFRR-_down_Volume(MW)'")
        return pd.Series(pd.NA, index=df.index)
    
    total_rows = len(df)
    print(f"   📊 Celkový počet riadkov v dátach: {total_rows}")
    
    # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
    # TimeHorizon = 'Daily'
    timehorizon_allowed = set(expand_allowed_values("TimeHorizon", ["Daily"]))
    timehorizon_mask = df[timehorizon_col].astype(str).map(_normalize).isin(timehorizon_allowed)
    timehorizon_count = timehorizon_mask.sum()
    print(f"   📋 TimeHorizon='Daily': {timehorizon_count} riadkov ({timehorizon_count/total_rows*100:.1f}%)")
    
    # ReserveType = 'Automatic Frequency Restoration Reserve (aFRR)' alebo 'aFRR'
    reservetype_allowed = set(expand_allowed_values("ReserveType", ["aFRR"]))
    reservetype_norm = df[reservetype_col].astype(str).map(_normalize)
    reservetype_mask = reservetype_norm.isin(reservetype_allowed)
    reservetype_mask |= reservetype_norm.str.contains("automatic frequency restoration reserve", case=False, na=False)
    reservetype_count = reservetype_mask.sum()
    print(f"   📋 ReserveType='aFRR': {reservetype_count} riadkov ({reservetype_count/total_rows*100:.1f}%)")
    if reservetype_count > 0 and reservetype_count < 10:
        unique_reservetypes = df.loc[reservetype_mask, reservetype_col].unique()[:5]
        print(f"      Príklady hodnôt: {list(unique_reservetypes)}")
    
    # Direction = 'Down'
    direction_allowed = set(expand_allowed_values("Direction", ["Down"]))
    direction_mask = df[direction_col].astype(str).map(_normalize).isin(direction_allowed)
    direction_count = direction_mask.sum()
    print(f"   📋 Direction='Down': {direction_count} riadkov ({direction_count/total_rows*100:.1f}%)")
    if direction_count > 0 and direction_count < 10:
        unique_directions = df.loc[direction_mask, direction_col].unique()[:5]
        print(f"      Príklady hodnôt: {list(unique_directions)}")
    
    # Kombinovaná maska - všetky podmienky musia byť splnené
    combined_mask = timehorizon_mask & reservetype_mask & direction_mask
    combined_count = combined_mask.sum()
    
    # Vytvoríme výsledný stĺpec
    result = pd.Series(pd.NA, index=df.index, dtype=object)
    
    # Pre riadky, ktoré spĺňajú podmienky, použijeme hodnotu z Volume(MW)
    if combined_mask.any():
        result.loc[combined_mask] = df.loc[combined_mask, volume_col]
        non_null_count = result.loc[combined_mask].notna().sum()
        print(f"   ✅ DOPLNENÉ: {non_null_count} riadkov s hodnotami (z {combined_count} spĺňajúcich podmienky)")
        
        # Časový rozsah
        if time_col is not None:
            matched_times = df.loc[combined_mask & result.notna(), time_col]
            if len(matched_times) > 0:
                print(f"   📅 Časový rozsah: od {matched_times.min()} do {matched_times.max()}")
                print(f"   📅 Posledný doplnený čas: {matched_times.max()}")
        
        # Štatistiky hodnôt
        values = result.loc[combined_mask].dropna()
        if len(values) > 0:
            try:
                numeric_values = pd.to_numeric(values, errors='coerce').dropna()
                if len(numeric_values) > 0:
                    print(f"   📊 Hodnoty: min={numeric_values.min():.2f}, max={numeric_values.max():.2f}, priemer={numeric_values.mean():.2f}")
            except Exception:
                pass
    else:
        print(f"   ❌ NEDOPLNENÉ: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
        print(f"   🔍 Diagnostika:")
        print(f"      - TimeHorizon='Daily': {timehorizon_count} riadkov")
        print(f"      - ReserveType='aFRR': {reservetype_count} riadkov")
        print(f"      - Direction='Down': {direction_count} riadkov")
        if timehorizon_count == 0:
            unique_timehorizons = df[timehorizon_col].unique()[:5]
            print(f"      ⚠️  TimeHorizon neobsahuje 'Daily'. Nájdené hodnoty: {list(unique_timehorizons)}")
        if reservetype_count == 0:
            unique_reservetypes = df[reservetype_col].unique()[:5]
            print(f"      ⚠️  ReserveType neobsahuje 'aFRR'. Nájdené hodnoty: {list(unique_reservetypes)}")
        if direction_count == 0:
            unique_directions = df[direction_col].unique()[:5]
            print(f"      ⚠️  Direction neobsahuje 'Down'. Nájdené hodnoty: {list(unique_directions)}")
    
    return result


def calculate_afrr_price(df: pd.DataFrame) -> pd.Series:
    """Vypočíta stĺpec 'aFRR-_down_Price(MW/ISP)' na základe podmienok:
    - TimeHorizon = 'Daily'
    - ReserveType = 'Automatic Frequency Restoration Reserve (aFRR)'
    - Direction = 'Down'
    Pre riadky, ktoré spĺňajú podmienky, použije hodnotu z Price(MW/ISP), inak NA.
    """
    print("   🔹 Vypočítavam stĺpec 'aFRR-_down_Price(MW/ISP)'...")
    
    # Nájdeme potrebné stĺpce
    try:
        timehorizon_col = find_column(df, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
        reservetype_col = find_column(df, FIELD_COLUMN_CANDIDATES["ReserveType"])
        direction_col = find_column(df, FIELD_COLUMN_CANDIDATES["Direction"])
        price_col = find_column(df, COLUMN_MAPPING["Price(MW/ISP)"])
        try:
            time_col = find_column(df, COLUMN_MAPPING["Čas"])
        except ValueError:
            time_col = None
    except ValueError as e:
        print(f"   ❌ CHYBA: Niektorý zo stĺpcov sa nenašiel: {e}")
        print(f"   ⚠️  Vytváram prázdny stĺpec 'aFRR-_down_Price(MW/ISP)'")
        return pd.Series(pd.NA, index=df.index)
    
    total_rows = len(df)
    print(f"   📊 Celkový počet riadkov v dátach: {total_rows}")
    
    # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
    timehorizon_allowed = set(expand_allowed_values("TimeHorizon", ["Daily"]))
    timehorizon_mask = df[timehorizon_col].astype(str).map(_normalize).isin(timehorizon_allowed)
    timehorizon_count = timehorizon_mask.sum()
    print(f"   📋 TimeHorizon='Daily': {timehorizon_count} riadkov ({timehorizon_count/total_rows*100:.1f}%)")
    
    reservetype_allowed = set(expand_allowed_values("ReserveType", ["aFRR"]))
    reservetype_norm = df[reservetype_col].astype(str).map(_normalize)
    reservetype_mask = reservetype_norm.isin(reservetype_allowed)
    reservetype_mask |= reservetype_norm.str.contains("automatic frequency restoration reserve", case=False, na=False)
    reservetype_count = reservetype_mask.sum()
    print(f"   📋 ReserveType='aFRR': {reservetype_count} riadkov ({reservetype_count/total_rows*100:.1f}%)")
    
    direction_allowed = set(expand_allowed_values("Direction", ["Down"]))
    direction_mask = df[direction_col].astype(str).map(_normalize).isin(direction_allowed)
    direction_count = direction_mask.sum()
    print(f"   📋 Direction='Down': {direction_count} riadkov ({direction_count/total_rows*100:.1f}%)")
    
    combined_mask = timehorizon_mask & reservetype_mask & direction_mask
    combined_count = combined_mask.sum()
    
    result = pd.Series(pd.NA, index=df.index, dtype=object)
    
    if combined_mask.any():
        result.loc[combined_mask] = df.loc[combined_mask, price_col]
        non_null_count = result.loc[combined_mask].notna().sum()
        print(f"   ✅ DOPLNENÉ: {non_null_count} riadkov s hodnotami (z {combined_count} spĺňajúcich podmienky)")
        
        if time_col is not None:
            matched_times = df.loc[combined_mask & result.notna(), time_col]
            if len(matched_times) > 0:
                print(f"   📅 Časový rozsah: od {matched_times.min()} do {matched_times.max()}")
                print(f"   📅 Posledný doplnený čas: {matched_times.max()}")
        
        values = result.loc[combined_mask].dropna()
        if len(values) > 0:
            try:
                numeric_values = pd.to_numeric(values, errors='coerce').dropna()
                if len(numeric_values) > 0:
                    print(f"   📊 Hodnoty: min={numeric_values.min():.2f}, max={numeric_values.max():.2f}, priemer={numeric_values.mean():.2f}")
            except Exception:
                pass
    else:
        print(f"   ❌ NEDOPLNENÉ: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
        print(f"   🔍 Diagnostika:")
        print(f"      - TimeHorizon='Daily': {timehorizon_count} riadkov")
        print(f"      - ReserveType='aFRR': {reservetype_count} riadkov")
        print(f"      - Direction='Down': {direction_count} riadkov")
        if timehorizon_count == 0:
            unique_timehorizons = df[timehorizon_col].unique()[:5]
            print(f"      ⚠️  TimeHorizon neobsahuje 'Daily'. Nájdené hodnoty: {list(unique_timehorizons)}")
        if reservetype_count == 0:
            unique_reservetypes = df[reservetype_col].unique()[:5]
            print(f"      ⚠️  ReserveType neobsahuje 'aFRR'. Nájdené hodnoty: {list(unique_reservetypes)}")
        if direction_count == 0:
            unique_directions = df[direction_col].unique()[:5]
            print(f"      ⚠️  Direction neobsahuje 'Down'. Nájdené hodnoty: {list(unique_directions)}")
    
    return result


def calculate_afrr_up_volume(df: pd.DataFrame) -> pd.Series:
    """Vypočíta stĺpec 'aFRR+_up_Volume(MW)' na základe podmienok:
    - TimeHorizon = 'Daily'
    - ReserveType = 'Automatic Frequency Restoration Reserve (aFRR)'
    - Direction = 'Up'
    Pre riadky, ktoré spĺňajú podmienky, použije hodnotu z Volume(MW), inak NA.
    """
    print("   🔹 Vypočítavam stĺpec 'aFRR+_up_Volume(MW)'...")
    
    # Nájdeme potrebné stĺpce
    try:
        timehorizon_col = find_column(df, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
        reservetype_col = find_column(df, FIELD_COLUMN_CANDIDATES["ReserveType"])
        direction_col = find_column(df, FIELD_COLUMN_CANDIDATES["Direction"])
        volume_col = find_column(df, COLUMN_MAPPING["Volume(MW)"])
        try:
            time_col = find_column(df, COLUMN_MAPPING["Čas"])
        except ValueError:
            time_col = None
    except ValueError as e:
        print(f"   ❌ CHYBA: Niektorý zo stĺpcov sa nenašiel: {e}")
        print(f"   ⚠️  Vytváram prázdny stĺpec 'aFRR+_up_Volume(MW)'")
        return pd.Series(pd.NA, index=df.index)
    
    total_rows = len(df)
    print(f"   📊 Celkový počet riadkov v dátach: {total_rows}")
    
    # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
    timehorizon_allowed = set(expand_allowed_values("TimeHorizon", ["Daily"]))
    timehorizon_mask = df[timehorizon_col].astype(str).map(_normalize).isin(timehorizon_allowed)
    timehorizon_count = timehorizon_mask.sum()
    print(f"   📋 TimeHorizon='Daily': {timehorizon_count} riadkov ({timehorizon_count/total_rows*100:.1f}%)")
    
    reservetype_allowed = set(expand_allowed_values("ReserveType", ["aFRR"]))
    reservetype_norm = df[reservetype_col].astype(str).map(_normalize)
    reservetype_mask = reservetype_norm.isin(reservetype_allowed)
    reservetype_mask |= reservetype_norm.str.contains("automatic frequency restoration reserve", case=False, na=False)
    reservetype_count = reservetype_mask.sum()
    print(f"   📋 ReserveType='aFRR': {reservetype_count} riadkov ({reservetype_count/total_rows*100:.1f}%)")
    
    direction_allowed = set(expand_allowed_values("Direction", ["Up"]))
    direction_mask = df[direction_col].astype(str).map(_normalize).isin(direction_allowed)
    direction_count = direction_mask.sum()
    print(f"   📋 Direction='Up': {direction_count} riadkov ({direction_count/total_rows*100:.1f}%)")
    
    combined_mask = timehorizon_mask & reservetype_mask & direction_mask
    combined_count = combined_mask.sum()
    
    result = pd.Series(pd.NA, index=df.index, dtype=object)
    
    if combined_mask.any():
        result.loc[combined_mask] = df.loc[combined_mask, volume_col]
        non_null_count = result.loc[combined_mask].notna().sum()
        print(f"   ✅ DOPLNENÉ: {non_null_count} riadkov s hodnotami (z {combined_count} spĺňajúcich podmienky)")
        
        if time_col is not None:
            matched_times = df.loc[combined_mask & result.notna(), time_col]
            if len(matched_times) > 0:
                print(f"   📅 Časový rozsah: od {matched_times.min()} do {matched_times.max()}")
                print(f"   📅 Posledný doplnený čas: {matched_times.max()}")
        
        values = result.loc[combined_mask].dropna()
        if len(values) > 0:
            try:
                numeric_values = pd.to_numeric(values, errors='coerce').dropna()
                if len(numeric_values) > 0:
                    print(f"   📊 Hodnoty: min={numeric_values.min():.2f}, max={numeric_values.max():.2f}, priemer={numeric_values.mean():.2f}")
            except Exception:
                pass
    else:
        print(f"   ❌ NEDOPLNENÉ: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
        print(f"   🔍 Diagnostika:")
        print(f"      - TimeHorizon='Daily': {timehorizon_count} riadkov")
        print(f"      - ReserveType='aFRR': {reservetype_count} riadkov")
        print(f"      - Direction='Up': {direction_count} riadkov")
        if timehorizon_count == 0:
            unique_timehorizons = df[timehorizon_col].unique()[:5]
            print(f"      ⚠️  TimeHorizon neobsahuje 'Daily'. Nájdené hodnoty: {list(unique_timehorizons)}")
        if reservetype_count == 0:
            unique_reservetypes = df[reservetype_col].unique()[:5]
            print(f"      ⚠️  ReserveType neobsahuje 'aFRR'. Nájdené hodnoty: {list(unique_reservetypes)}")
        if direction_count == 0:
            unique_directions = df[direction_col].unique()[:5]
            print(f"      ⚠️  Direction neobsahuje 'Up'. Nájdené hodnoty: {list(unique_directions)}")
    
    return result


def calculate_afrr_up_price(df: pd.DataFrame) -> pd.Series:
    """Vypočíta stĺpec 'aFRR+_up_Price(MW/ISP)' na základe podmienok:
    - TimeHorizon = 'Daily'
    - ReserveType = 'Automatic Frequency Restoration Reserve (aFRR)'
    - Direction = 'Up'
    Pre riadky, ktoré spĺňajú podmienky, použije hodnotu z Price(MW/ISP), inak NA.
    """
    print("   🔹 Vypočítavam stĺpec 'aFRR+_up_Price(MW/ISP)'...")
    
    # Nájdeme potrebné stĺpce
    try:
        timehorizon_col = find_column(df, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
        reservetype_col = find_column(df, FIELD_COLUMN_CANDIDATES["ReserveType"])
        direction_col = find_column(df, FIELD_COLUMN_CANDIDATES["Direction"])
        price_col = find_column(df, COLUMN_MAPPING["Price(MW/ISP)"])
        try:
            time_col = find_column(df, COLUMN_MAPPING["Čas"])
        except ValueError:
            time_col = None
    except ValueError as e:
        print(f"   ❌ CHYBA: Niektorý zo stĺpcov sa nenašiel: {e}")
        print(f"   ⚠️  Vytváram prázdny stĺpec 'aFRR+_up_Price(MW/ISP)'")
        return pd.Series(pd.NA, index=df.index)
    
    total_rows = len(df)
    print(f"   📊 Celkový počet riadkov v dátach: {total_rows}")
    
    # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
    timehorizon_allowed = set(expand_allowed_values("TimeHorizon", ["Daily"]))
    timehorizon_mask = df[timehorizon_col].astype(str).map(_normalize).isin(timehorizon_allowed)
    timehorizon_count = timehorizon_mask.sum()
    print(f"   📋 TimeHorizon='Daily': {timehorizon_count} riadkov ({timehorizon_count/total_rows*100:.1f}%)")
    
    reservetype_allowed = set(expand_allowed_values("ReserveType", ["aFRR"]))
    reservetype_norm = df[reservetype_col].astype(str).map(_normalize)
    reservetype_mask = reservetype_norm.isin(reservetype_allowed)
    reservetype_mask |= reservetype_norm.str.contains("automatic frequency restoration reserve", case=False, na=False)
    reservetype_count = reservetype_mask.sum()
    print(f"   📋 ReserveType='aFRR': {reservetype_count} riadkov ({reservetype_count/total_rows*100:.1f}%)")
    
    direction_allowed = set(expand_allowed_values("Direction", ["Up"]))
    direction_mask = df[direction_col].astype(str).map(_normalize).isin(direction_allowed)
    direction_count = direction_mask.sum()
    print(f"   📋 Direction='Up': {direction_count} riadkov ({direction_count/total_rows*100:.1f}%)")
    
    combined_mask = timehorizon_mask & reservetype_mask & direction_mask
    combined_count = combined_mask.sum()
    
    result = pd.Series(pd.NA, index=df.index, dtype=object)
    
    if combined_mask.any():
        result.loc[combined_mask] = df.loc[combined_mask, price_col]
        non_null_count = result.loc[combined_mask].notna().sum()
        print(f"   ✅ DOPLNENÉ: {non_null_count} riadkov s hodnotami (z {combined_count} spĺňajúcich podmienky)")
        
        if time_col is not None:
            matched_times = df.loc[combined_mask & result.notna(), time_col]
            if len(matched_times) > 0:
                print(f"   📅 Časový rozsah: od {matched_times.min()} do {matched_times.max()}")
                print(f"   📅 Posledný doplnený čas: {matched_times.max()}")
        
        values = result.loc[combined_mask].dropna()
        if len(values) > 0:
            try:
                numeric_values = pd.to_numeric(values, errors='coerce').dropna()
                if len(numeric_values) > 0:
                    print(f"   📊 Hodnoty: min={numeric_values.min():.2f}, max={numeric_values.max():.2f}, priemer={numeric_values.mean():.2f}")
            except Exception:
                pass
    else:
        print(f"   ❌ NEDOPLNENÉ: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
        print(f"   🔍 Diagnostika:")
        print(f"      - TimeHorizon='Daily': {timehorizon_count} riadkov")
        print(f"      - ReserveType='aFRR': {reservetype_count} riadkov")
        print(f"      - Direction='Up': {direction_count} riadkov")
        if timehorizon_count == 0:
            unique_timehorizons = df[timehorizon_col].unique()[:5]
            print(f"      ⚠️  TimeHorizon neobsahuje 'Daily'. Nájdené hodnoty: {list(unique_timehorizons)}")
        if reservetype_count == 0:
            unique_reservetypes = df[reservetype_col].unique()[:5]
            print(f"      ⚠️  ReserveType neobsahuje 'aFRR'. Nájdené hodnoty: {list(unique_reservetypes)}")
        if direction_count == 0:
            unique_directions = df[direction_col].unique()[:5]
            print(f"      ⚠️  Direction neobsahuje 'Up'. Nájdené hodnoty: {list(unique_directions)}")
    
    return result


def calculate_mfrr_down_volume_specific(df: pd.DataFrame) -> pd.Series:
    """Vypočíta stĺpec 'mFRR+_down_Volume(MW)_Specific' na základe podmienok:
    - TimeHorizon = 'Daily'
    - ReserveType = 'Manual Frequency Restoration Reserve (mFRR)'
    - TypeOfProduct = 'Specific'
    - ReserveSource = 'Mixed'
    - Direction = 'Up'
    Pre riadky, ktoré spĺňajú podmienky, použije hodnotu z Volume(MW), inak NA.
    """
    print("   🔹 Vypočítavam stĺpec 'mFRR+_down_Volume(MW)_Specific'...")
    
    # Nájdeme potrebné stĺpce
    try:
        timehorizon_col = find_column(df, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
        reservetype_col = find_column(df, FIELD_COLUMN_CANDIDATES["ReserveType"])
        typeofproduct_col = find_column(df, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
        reservesource_col = find_column(df, FIELD_COLUMN_CANDIDATES["ReserveSource"])
        direction_col = find_column(df, FIELD_COLUMN_CANDIDATES["Direction"])
        volume_col = find_column(df, COLUMN_MAPPING["Volume(MW)"])
        try:
            time_col = find_column(df, COLUMN_MAPPING["Čas"])
        except ValueError:
            time_col = None
    except ValueError as e:
        print(f"   ❌ CHYBA: Niektorý zo stĺpcov sa nenašiel: {e}")
        print(f"   ⚠️  Vytváram prázdny stĺpec 'mFRR+_down_Volume(MW)_Specific'")
        return pd.Series(pd.NA, index=df.index)
    
    total_rows = len(df)
    print(f"   📊 Celkový počet riadkov v dátach: {total_rows}")
    
    # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
    timehorizon_allowed = set(expand_allowed_values("TimeHorizon", ["Daily"]))
    timehorizon_mask = df[timehorizon_col].astype(str).map(_normalize).isin(timehorizon_allowed)
    timehorizon_count = timehorizon_mask.sum()
    print(f"   📋 TimeHorizon='Daily': {timehorizon_count} riadkov ({timehorizon_count/total_rows*100:.1f}%)")
    
    reservetype_allowed = set(expand_allowed_values("ReserveType", ["mFRR"]))
    reservetype_norm = df[reservetype_col].astype(str).map(_normalize)
    reservetype_mask = reservetype_norm.isin(reservetype_allowed)
    reservetype_mask |= reservetype_norm.str.contains("manual frequency restoration reserve", case=False, na=False)
    reservetype_count = reservetype_mask.sum()
    print(f"   📋 ReserveType='mFRR': {reservetype_count} riadkov ({reservetype_count/total_rows*100:.1f}%)")
    
    typeofproduct_allowed = set(expand_allowed_values("TypeOfProduct", ["Specific"]))
    typeofproduct_mask = df[typeofproduct_col].astype(str).map(_normalize).isin(typeofproduct_allowed)
    typeofproduct_count = typeofproduct_mask.sum()
    print(f"   📋 TypeOfProduct='Specific': {typeofproduct_count} riadkov ({typeofproduct_count/total_rows*100:.1f}%)")
    
    reservesource_allowed = set(expand_allowed_values("ReserveSource", ["Mixed"]))
    reservesource_mask = df[reservesource_col].astype(str).map(_normalize).isin(reservesource_allowed)
    reservesource_count = reservesource_mask.sum()
    print(f"   📋 ReserveSource='Mixed': {reservesource_count} riadkov ({reservesource_count/total_rows*100:.1f}%)")
    
    direction_allowed = set(expand_allowed_values("Direction", ["Up"]))
    direction_mask = df[direction_col].astype(str).map(_normalize).isin(direction_allowed)
    direction_count = direction_mask.sum()
    print(f"   📋 Direction='Up': {direction_count} riadkov ({direction_count/total_rows*100:.1f}%)")
    
    # Kombinovaná maska - všetky podmienky musia byť splnené
    combined_mask = timehorizon_mask & reservetype_mask & typeofproduct_mask & reservesource_mask & direction_mask
    combined_count = combined_mask.sum()
    
    # Vytvoríme výsledný stĺpec
    result = pd.Series(pd.NA, index=df.index, dtype=object)
    
    # Pre riadky, ktoré spĺňajú podmienky, použijeme hodnotu z Volume(MW)
    if combined_mask.any():
        result.loc[combined_mask] = df.loc[combined_mask, volume_col]
        non_null_count = result.loc[combined_mask].notna().sum()
        print(f"   ✅ DOPLNENÉ: {non_null_count} riadkov s hodnotami (z {combined_count} spĺňajúcich podmienky)")
        
        if time_col is not None:
            matched_times = df.loc[combined_mask & result.notna(), time_col]
            if len(matched_times) > 0:
                print(f"   📅 Časový rozsah: od {matched_times.min()} do {matched_times.max()}")
                print(f"   📅 Posledný doplnený čas: {matched_times.max()}")
        
        values = result.loc[combined_mask].dropna()
        if len(values) > 0:
            try:
                numeric_values = pd.to_numeric(values, errors='coerce').dropna()
                if len(numeric_values) > 0:
                    print(f"   📊 Hodnoty: min={numeric_values.min():.2f}, max={numeric_values.max():.2f}, priemer={numeric_values.mean():.2f}")
            except Exception:
                pass
    else:
        print(f"   ❌ NEDOPLNENÉ: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
        print(f"   🔍 Diagnostika:")
        print(f"      - TimeHorizon='Daily': {timehorizon_count} riadkov")
        print(f"      - ReserveType='mFRR': {reservetype_count} riadkov")
        print(f"      - TypeOfProduct='Specific': {typeofproduct_count} riadkov")
        print(f"      - ReserveSource='Mixed': {reservesource_count} riadkov")
        print(f"      - Direction='Up': {direction_count} riadkov")
        if timehorizon_count == 0:
            unique_timehorizons = df[timehorizon_col].unique()[:5]
            print(f"      ⚠️  TimeHorizon neobsahuje 'Daily'. Nájdené hodnoty: {list(unique_timehorizons)}")
        if reservetype_count == 0:
            unique_reservetypes = df[reservetype_col].unique()[:5]
            print(f"      ⚠️  ReserveType neobsahuje 'mFRR'. Nájdené hodnoty: {list(unique_reservetypes)}")
        if typeofproduct_count == 0:
            unique_typeofproducts = df[typeofproduct_col].unique()[:5]
            print(f"      ⚠️  TypeOfProduct neobsahuje 'Specific'. Nájdené hodnoty: {list(unique_typeofproducts)}")
        if reservesource_count == 0:
            unique_reservesources = df[reservesource_col].unique()[:5]
            print(f"      ⚠️  ReserveSource neobsahuje 'Mixed'. Nájdené hodnoty: {list(unique_reservesources)}")
        if direction_count == 0:
            unique_directions = df[direction_col].unique()[:5]
            print(f"      ⚠️  Direction neobsahuje 'Up'. Nájdené hodnoty: {list(unique_directions)}")
    
    return result


def calculate_mfrr_down_price_specific(df: pd.DataFrame) -> pd.Series:
    """Vypočíta stĺpec 'mFRR+_down_Price(MW/ISP)_Specific' na základe podmienok:
    - TimeHorizon = 'Daily'
    - ReserveType = 'Manual Frequency Restoration Reserve (mFRR)'
    - TypeOfProduct = 'Specific'
    - ReserveSource = 'Mixed'
    - Direction = 'Up'
    Pre riadky, ktoré spĺňajú podmienky, použije hodnotu z Price(MW/ISP), inak NA.
    """
    print("   🔹 Vypočítavam stĺpec 'mFRR+_down_Price(MW/ISP)_Specific'...")
    
    # Nájdeme potrebné stĺpce
    try:
        timehorizon_col = find_column(df, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
        reservetype_col = find_column(df, FIELD_COLUMN_CANDIDATES["ReserveType"])
        typeofproduct_col = find_column(df, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
        reservesource_col = find_column(df, FIELD_COLUMN_CANDIDATES["ReserveSource"])
        direction_col = find_column(df, FIELD_COLUMN_CANDIDATES["Direction"])
        price_col = find_column(df, COLUMN_MAPPING["Price(MW/ISP)"])
        try:
            time_col = find_column(df, COLUMN_MAPPING["Čas"])
        except ValueError:
            time_col = None
    except ValueError as e:
        print(f"   ❌ CHYBA: Niektorý zo stĺpcov sa nenašiel: {e}")
        print(f"   ⚠️  Vytváram prázdny stĺpec 'mFRR+_down_Price(MW/ISP)_Specific'")
        return pd.Series(pd.NA, index=df.index)
    
    total_rows = len(df)
    print(f"   📊 Celkový počet riadkov v dátach: {total_rows}")
    
    # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
    timehorizon_allowed = set(expand_allowed_values("TimeHorizon", ["Daily"]))
    timehorizon_mask = df[timehorizon_col].astype(str).map(_normalize).isin(timehorizon_allowed)
    timehorizon_count = timehorizon_mask.sum()
    print(f"   📋 TimeHorizon='Daily': {timehorizon_count} riadkov ({timehorizon_count/total_rows*100:.1f}%)")
    
    reservetype_allowed = set(expand_allowed_values("ReserveType", ["mFRR"]))
    reservetype_norm = df[reservetype_col].astype(str).map(_normalize)
    reservetype_mask = reservetype_norm.isin(reservetype_allowed)
    reservetype_mask |= reservetype_norm.str.contains("manual frequency restoration reserve", case=False, na=False)
    reservetype_count = reservetype_mask.sum()
    print(f"   📋 ReserveType='mFRR': {reservetype_count} riadkov ({reservetype_count/total_rows*100:.1f}%)")
    
    typeofproduct_allowed = set(expand_allowed_values("TypeOfProduct", ["Specific"]))
    typeofproduct_mask = df[typeofproduct_col].astype(str).map(_normalize).isin(typeofproduct_allowed)
    typeofproduct_count = typeofproduct_mask.sum()
    print(f"   📋 TypeOfProduct='Specific': {typeofproduct_count} riadkov ({typeofproduct_count/total_rows*100:.1f}%)")
    
    reservesource_allowed = set(expand_allowed_values("ReserveSource", ["Mixed"]))
    reservesource_mask = df[reservesource_col].astype(str).map(_normalize).isin(reservesource_allowed)
    reservesource_count = reservesource_mask.sum()
    print(f"   📋 ReserveSource='Mixed': {reservesource_count} riadkov ({reservesource_count/total_rows*100:.1f}%)")
    
    direction_allowed = set(expand_allowed_values("Direction", ["Up"]))
    direction_mask = df[direction_col].astype(str).map(_normalize).isin(direction_allowed)
    direction_count = direction_mask.sum()
    print(f"   📋 Direction='Up': {direction_count} riadkov ({direction_count/total_rows*100:.1f}%)")
    
    # Kombinovaná maska - všetky podmienky musia byť splnené
    combined_mask = timehorizon_mask & reservetype_mask & typeofproduct_mask & reservesource_mask & direction_mask
    combined_count = combined_mask.sum()
    
    # Vytvoríme výsledný stĺpec
    result = pd.Series(pd.NA, index=df.index, dtype=object)
    
    # Pre riadky, ktoré spĺňajú podmienky, použijeme hodnotu z Price(MW/ISP)
    if combined_mask.any():
        result.loc[combined_mask] = df.loc[combined_mask, price_col]
        non_null_count = result.loc[combined_mask].notna().sum()
        print(f"   ✅ DOPLNENÉ: {non_null_count} riadkov s hodnotami (z {combined_count} spĺňajúcich podmienky)")
        
        if time_col is not None:
            matched_times = df.loc[combined_mask & result.notna(), time_col]
            if len(matched_times) > 0:
                print(f"   📅 Časový rozsah: od {matched_times.min()} do {matched_times.max()}")
                print(f"   📅 Posledný doplnený čas: {matched_times.max()}")
        
        values = result.loc[combined_mask].dropna()
        if len(values) > 0:
            try:
                numeric_values = pd.to_numeric(values, errors='coerce').dropna()
                if len(numeric_values) > 0:
                    print(f"   📊 Hodnoty: min={numeric_values.min():.2f}, max={numeric_values.max():.2f}, priemer={numeric_values.mean():.2f}")
            except Exception:
                pass
    else:
        print(f"   ❌ NEDOPLNENÉ: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
        print(f"   🔍 Diagnostika:")
        print(f"      - TimeHorizon='Daily': {timehorizon_count} riadkov")
        print(f"      - ReserveType='mFRR': {reservetype_count} riadkov")
        print(f"      - TypeOfProduct='Specific': {typeofproduct_count} riadkov")
        print(f"      - ReserveSource='Mixed': {reservesource_count} riadkov")
        print(f"      - Direction='Up': {direction_count} riadkov")
        if timehorizon_count == 0:
            unique_timehorizons = df[timehorizon_col].unique()[:5]
            print(f"      ⚠️  TimeHorizon neobsahuje 'Daily'. Nájdené hodnoty: {list(unique_timehorizons)}")
        if reservetype_count == 0:
            unique_reservetypes = df[reservetype_col].unique()[:5]
            print(f"      ⚠️  ReserveType neobsahuje 'mFRR'. Nájdené hodnoty: {list(unique_reservetypes)}")
        if typeofproduct_count == 0:
            unique_typeofproducts = df[typeofproduct_col].unique()[:5]
            print(f"      ⚠️  TypeOfProduct neobsahuje 'Specific'. Nájdené hodnoty: {list(unique_typeofproducts)}")
        if reservesource_count == 0:
            unique_reservesources = df[reservesource_col].unique()[:5]
            print(f"      ⚠️  ReserveSource neobsahuje 'Mixed'. Nájdené hodnoty: {list(unique_reservesources)}")
        if direction_count == 0:
            unique_directions = df[direction_col].unique()[:5]
            print(f"      ⚠️  Direction neobsahuje 'Up'. Nájdené hodnoty: {list(unique_directions)}")
    
    return result


def convert_csv_to_excel(input_csv: Path | Sequence[Path], output_excel: Path) -> None:
    """Konvertuje jeden alebo viacero CSV súborov do Excel formátu.
    
    Args:
        input_csv: Jeden CSV súbor (Path) alebo zoznam CSV súborov (Sequence[Path])
        output_excel: Výstupný Excel súbor
    """
    print("=" * 80)
    print("▶ ŠTART KONVERZIE")
    
    # Normalizujeme vstup - ak je jeden súbor, urobíme z neho zoznam
    if isinstance(input_csv, Path):
        input_files = [input_csv]
    else:
        input_files = list(input_csv)
    
    if len(input_files) == 0:
        raise ValueError("Musíte zadať aspoň jeden vstupný CSV súbor")
    
    print(f"📄 Vstupné CSV súbory ({len(input_files)}):")
    for i, csv_file in enumerate(input_files, 1):
        print(f"   {i}. {csv_file}")
    print(f"📊 Výstupný Excel   : {output_excel}")

    # Validácia existencie vstupných súborov
    for csv_file in input_files:
        if not csv_file.exists():
            raise FileNotFoundError(f"Vstupný CSV súbor neexistuje: {csv_file}")
        if not csv_file.is_file():
            raise ValueError(f"Cesta neukazuje na súbor: {csv_file}")

    # Načítame všetky CSV súbory a zlúčime ich
    print("\n👉 Načítavam CSV súbory (autodetekcia oddeľovača)…")
    dataframes = []
    
    for i, csv_file in enumerate(input_files, 1):
        print(f"   📂 Načítavam súbor {i}/{len(input_files)}: {csv_file.name}")
        try:
            df = pd.read_csv(csv_file, sep=None, engine="python")
            print(f"      ✅ Načítané: {len(df)} riadkov, {len(df.columns)} stĺpcov")
            dataframes.append(df)
        except pd.errors.EmptyDataError:
            print(f"      ⚠️  Súbor je prázdny, preskakujem")
            continue
        except Exception as e:
            raise ValueError(f"Chyba pri načítaní CSV súboru {csv_file}: {e}") from e
    
    if len(dataframes) == 0:
        raise ValueError("Žiadny CSV súbor neobsahuje dáta")
    
    # Zlúčime všetky DataFrames do jedného
    print(f"\n👉 Zlúčim dáta z {len(dataframes)} súborov...")
    df = pd.concat(dataframes, ignore_index=True)
    print("✅ Všetky CSV súbory načítané a zlúčené")
    print(f"📐 Celkový počet riadkov : {len(df)}")
    print(f"📐 Celkový počet stĺpcov : {len(df.columns)}")

    # Kontrola prázdneho CSV
    if df.empty:
        raise ValueError("CSV súbor neobsahuje žiadne riadky")
    if len(df.columns) == 0:
        raise ValueError("CSV súbor neobsahuje žiadne stĺpce")

    print("\n👉 Stĺpce nájdené v CSV:")
    for col in df.columns:
        print(f"   - {col}")

    # Kontrola, či existujú nejaké pravidlá
    if not ROW_RULES:
        raise ValueError("ROW_RULES je prázdny - nie sú definované žiadne hárky")

    output_excel.parent.mkdir(parents=True, exist_ok=True)
    
    # Kontrola, či výstupný súbor nie je už otvorený alebo read-only
    if output_excel.exists():
        if not output_excel.is_file():
            raise ValueError(f"Výstupná cesta neukazuje na súbor: {output_excel}")
        # Skúsime otvoriť súbor na zápis, aby sme zistili, či nie je už otvorený
        try:
            test_file = output_excel.open('r+b')
            test_file.close()
        except PermissionError:
            raise PermissionError(
                f"❌ CHYBA 13: Výstupný Excel súbor je už otvorený alebo nemáte oprávnenia na zápis:\n"
                f"   {output_excel}\n\n"
                f"💡 Riešenie:\n"
                f"   1. Zatvorte Excel súbor, ak je otvorený v Exceli alebo inej aplikácii\n"
                f"   2. Skontrolujte, či máte oprávnenia na zápis do tohto priečinka\n"
                f"   3. Skúste zvoliť inú cestu pre výstupný súbor"
            ) from None
    
    print("\n👉 Vytváram ExcelWriter…")

    # Sledovanie názvov hárkov pre detekciu duplicít
    used_sheet_names: Dict[str, int] = {}

    try:
        with pd.ExcelWriter(output_excel, engine="openpyxl") as writer:
            for sheet_name, rule in ROW_RULES.items():
                df_sheet = filter_df_for_rule(df, sheet_name, rule)

                if df_sheet.empty:
                    print(f"   ⚠️ Hárok '{sheet_name}': žiadne riadky, preskakujem.")
                    continue

                column_map = map_columns(df_sheet.columns)
                renamed = df_sheet.rename(columns=column_map)

                # Vypočítame a pridáme stĺpec aFRR-_down_Volume(MW)
                if "aFRR-_down_Volume(MW)" in OUTPUT_COLUMNS:
                    renamed["aFRR-_down_Volume(MW)"] = calculate_afrr_volume(df_sheet)

                # Vypočítame a pridáme stĺpec aFRR-_down_Price(MW/ISP)
                if "aFRR-_down_Price(MW/ISP)" in OUTPUT_COLUMNS:
                    renamed["aFRR-_down_Price(MW/ISP)"] = calculate_afrr_price(df_sheet)

                # Vypočítame a pridáme stĺpec aFRR+_up_Volume(MW)
                if "aFRR+_up_Volume(MW)" in OUTPUT_COLUMNS:
                    renamed["aFRR+_up_Volume(MW)"] = calculate_afrr_up_volume(df_sheet)

                # Vypočítame a pridáme stĺpec aFRR+_up_Price(MW/ISP)
                if "aFRR+_up_Price(MW/ISP)" in OUTPUT_COLUMNS:
                    renamed["aFRR+_up_Price(MW/ISP)"] = calculate_afrr_up_price(df_sheet)

                # Vypočítame a pridáme stĺpec mFRR+_down_Volume(MW)_Specific
                if "mFRR+_down_Volume(MW)_Specific" in OUTPUT_COLUMNS:
                    renamed["mFRR+_down_Volume(MW)_Specific"] = calculate_mfrr_down_volume_specific(df_sheet)

                # Vypočítame a pridáme stĺpec mFRR+_down_Price(MW/ISP)_Specific
                if "mFRR+_down_Price(MW/ISP)_Specific" in OUTPUT_COLUMNS:
                    renamed["mFRR+_down_Price(MW/ISP)_Specific"] = calculate_mfrr_down_price_specific(df_sheet)

                missing_cols = [col for col in OUTPUT_COLUMNS if col not in renamed.columns]
                if missing_cols:
                    print("   ⚠️ Chýbajúce stĺpce – vytváram prázdne:")
                    for col in missing_cols:
                        print(f"      - {col}")
                        renamed[col] = pd.NA

                ordered = renamed.reindex(columns=OUTPUT_COLUMNS)
                
                # Zoskupenie riadkov podľa času - ak majú rovnaký čas, zlúčime hodnoty z aFRR stĺpcov
                if "Čas" in ordered.columns:
                    # Stĺpce, ktoré chceme zlúčiť pre rovnaký čas
                    afrr_columns = [
                        "aFRR+_up_Volume(MW)",
                        "aFRR+_up_Price(MW/ISP)",
                        "aFRR-_down_Volume(MW)",
                        "aFRR-_down_Price(MW/ISP)"
                    ]
                    
                    # Zistíme, ktoré z týchto stĺpcov skutočne existujú
                    existing_afrr_cols = [col for col in afrr_columns if col in ordered.columns]
                    
                    if existing_afrr_cols:
                        print(f"   🔹 Zoskupujem riadky podľa času a zlúčim hodnoty z aFRR stĺpcov...")
                        before_count = len(ordered)
                        
                        # Zoskupíme podľa času
                        # Pre aFRR stĺpce: zlúčime hodnoty (sum pre čísla, alebo prvá hodnota ak je len jedna)
                        # Pre ostatné stĺpce: vezmeme prvú hodnotu
                        # KONTROLA: Ak sa pokúsi vyplniť bunka, ktorá už má hodnotu, oznámime to
                        
                        # Najprv skontrolujeme, či existujú duplicitné časy s hodnotami v rovnakých stĺpcoch
                        # VÝNIMKA: AreaCode stĺpec sa neberie do úvahy pri varovaní
                        warnings_found = []
                        for time_val in ordered["Čas"].unique():
                            time_rows = ordered[ordered["Čas"] == time_val]
                            if len(time_rows) > 1:
                                # Skontrolujeme každý stĺpec
                                for col in ordered.columns:
                                    if col == "Čas" or col == "AreaCode":
                                        continue  # Preskočíme Čas a AreaCode
                                    non_null_values = time_rows[col].dropna()
                                    if len(non_null_values) > 1:
                                        # Ak je viac hodnôt v tom istom stĺpci pre rovnaký čas
                                        values_list = [str(v) for v in non_null_values.values[:5]]
                                        if len(non_null_values) > 5:
                                            values_list.append(f"... (celkom {len(non_null_values)} hodnôt)")
                                        warnings_found.append({
                                            "čas": time_val,
                                            "stĺpec": col,
                                            "hodnoty": ", ".join(values_list),
                                            "počet": len(non_null_values)
                                        })
                        
                        # Vypíšeme varovania
                        if warnings_found:
                            print(f"   ⚠️  VAROVANIE: Našlo sa {len(warnings_found)} prípadov, kde sa pokúsi vyplniť bunka viackrát:")
                            for warning in warnings_found[:10]:  # Zobrazíme max 10 varovaní
                                print(f"      - Čas '{warning['čas']}', stĺpec '{warning['stĺpec']}': {warning['hodnoty']}")
                            if len(warnings_found) > 10:
                                print(f"      ... a ďalších {len(warnings_found) - 10} prípadov")
                        
                        def aggregate_afrr(x):
                            """Agreguje hodnoty - pre čísla sum, pre text prvá hodnota"""
                            non_null = x.dropna()
                            if len(non_null) == 0:
                                return pd.NA
                            if pd.api.types.is_numeric_dtype(x):
                                return non_null.sum() if len(non_null) > 0 else pd.NA
                            else:
                                return non_null.iloc[0] if len(non_null) > 0 else pd.NA
                        
                        def aggregate_other(x):
                            """Agreguje ostatné stĺpce - vezme prvú hodnotu"""
                            non_null = x.dropna()
                            if len(non_null) == 0:
                                return pd.NA
                            return non_null.iloc[0]
                        
                        # Vytvoríme dict pre agregáciu
                        agg_dict = {}
                        for col in ordered.columns:
                            if col == "Čas":
                                continue  # Čas je groupby kľúč
                            elif col in existing_afrr_cols:
                                agg_dict[col] = aggregate_afrr
                            else:
                                # Pre ostatné stĺpce vezmeme prvú hodnotu
                                agg_dict[col] = aggregate_other
                        
                        grouped = ordered.groupby("Čas", as_index=False).agg(agg_dict)
                        
                        after_count = len(grouped)
                        print(f"   ✅ Zoskupené: {before_count} riadkov → {after_count} riadkov (podľa času)")
                        
                        ordered = grouped
                
                # Vytvorenie bezpečného názvu hárku (max 31 znakov, bez duplicít)
                safe_sheet_name = sheet_name[:31]
                
                # Kontrola a riešenie duplicít
                if safe_sheet_name in used_sheet_names:
                    used_sheet_names[safe_sheet_name] += 1
                    counter = used_sheet_names[safe_sheet_name]
                    # Skrátime názov, aby sme mohli pridať číslo
                    base_name = safe_sheet_name[:27]  # 27 + "_1" = 29 znakov
                    safe_sheet_name = f"{base_name}_{counter}"
                else:
                    used_sheet_names[safe_sheet_name] = 0
                
                # Finálna kontrola dĺžky (Excel limit je 31 znakov)
                if len(safe_sheet_name) > 31:
                    safe_sheet_name = safe_sheet_name[:31]

                print(f"   👉 Ukladám hárok '{safe_sheet_name}' ({len(ordered)} riadkov)…")
                try:
                    ordered.to_excel(writer, sheet_name=safe_sheet_name, index=False)
                except ValueError as e:
                    if "already exists" in str(e).lower() or "duplicate" in str(e).lower():
                        raise ValueError(
                            f"Duplicitný názov hárku '{safe_sheet_name}'. "
                            f"Skúste upraviť ROW_RULES, aby mali hárky jedinečné názvy."
                        ) from e
                    raise
                print(f"   ✅ Hárok '{safe_sheet_name}' uložený")
    except PermissionError as e:
        raise PermissionError(
            f"❌ CHYBA 13: Nemáte oprávnenia na zápis do výstupného súboru:\n"
            f"   {output_excel}\n\n"
            f"💡 Možné príčiny:\n"
            f"   1. Súbor je už otvorený v Exceli alebo inej aplikácii - ZATVORTE HO\n"
            f"   2. Nemáte oprávnenia na zápis do tohto priečinka\n"
            f"   3. Súbor je označený ako read-only\n"
            f"   4. Antivírus alebo iný program blokuje prístup\n\n"
            f"💡 Riešenie:\n"
            f"   - Zatvorte všetky okná Excelu, ktoré môžu mať tento súbor otvorený\n"
            f"   - Skúste zvoliť inú cestu pre výstupný súbor\n"
            f"   - Spustite program ako administrátor (ak je problém s oprávneniami)"
        ) from e
    except Exception as e:
        # Pre iné chyby pri zápise
        if "Permission denied" in str(e) or "errno 13" in str(e).lower():
            raise PermissionError(
                f"❌ CHYBA 13: Problém s oprávneniami pri zápise do súboru:\n"
                f"   {output_excel}\n\n"
                f"💡 Zatvorte súbor, ak je otvorený, alebo zvoľte inú cestu."
            ) from e
        raise

    print("\n✅ HOTOVO – Excel so všetkými hárkami uložený")
    print("=" * 80)


# ============================================================================
# GUI
# ============================================================================

def run_gui() -> None:
    """Jednoduché okno: vybrať CSV, vybrať výstupný Excel, spustiť konverziu."""
    if tk is None:
        print("❌ GUI nie je dostupný - tkinter nie je nainštalovaný")
        print("📦 Pre GUI nainštalujte tkinter (obvykle je súčasťou Pythonu)")
        sys.exit(1)
    
    # Type guard - po kontrole vieme, že tk nie je None
    assert tk is not None, "tkinter musí byť dostupný"

    def choose_input():
        paths = filedialog.askopenfilenames(
            title="Vyber CSV súbory (môžete vybrať viacero)",
            filetypes=[("CSV súbory", "*.csv"), ("Všetky súbory", "*.*")],
        )
        if paths:
            # Zlúčime cesty do jedného reťazca oddeleného čiarkami
            paths_str = "; ".join(paths)
            entry_input.delete(0, END)
            entry_input.insert(0, paths_str)

            # predvyplň výstup: rovnaký priečinok ako prvý súbor + '_vystup.xlsx'
            if paths:
                p = Path(paths[0])
                default_out = p.with_stem(p.stem + "_vystup").with_suffix(".xlsx")
                entry_output.delete(0, END)
                entry_output.insert(0, str(default_out))

    def choose_output():
        path = filedialog.asksaveasfilename(
            title="Kam uložiť Excel",
            defaultextension=".xlsx",
            filetypes=[("Excel súbory", "*.xlsx"), ("Všetky súbory", "*.*")],
        )
        if path:
            entry_output.delete(0, END)
            entry_output.insert(0, path)

    def run_conversion():
        in_paths_str = entry_input.get().strip()
        out_path = entry_output.get().strip()

        if not in_paths_str:
            messagebox.showerror("Chyba", "Prosím, vyber aspoň jeden vstupný CSV súbor.")
            return
        if not out_path:
            messagebox.showerror("Chyba", "Prosím, zadaj cestu k výstupnému Excelu.")
            return

        # Rozdelíme cesty (môžu byť oddelené čiarkou alebo bodkočiarkou)
        in_paths = [Path(p.strip()) for p in in_paths_str.replace(";", ",").split(",") if p.strip()]

        try:
            convert_csv_to_excel(in_paths, Path(out_path))
        except Exception as exc:
            import traceback
            error_msg = f"{str(exc)}\n\nDetail:\n{traceback.format_exc()}"
            messagebox.showerror("Chyba pri konverzii", error_msg)
            return

        messagebox.showinfo("Hotovo", f"Excel bol uložený do:\n{out_path}")

    root = tk.Tk()
    root.title("CSV → Excel konvertor")

    # layout
    root.columnconfigure(1, weight=1)

    # Vstupné súbory
    tk.Label(root, text="Vstupné CSV súbory:").grid(row=0, column=0, padx=8, pady=8, sticky="w")
    entry_input = tk.Entry(root)
    entry_input.grid(row=0, column=1, padx=8, pady=8, sticky="we")
    btn_input = tk.Button(root, text="Vybrať…", command=choose_input)
    tk.Label(root, text="(môžete vybrať viacero súborov)", font=("Arial", 8), fg="gray").grid(row=0, column=3, padx=4, pady=8, sticky="w")
    btn_input.grid(row=0, column=2, padx=8, pady=8)

    # Výstupný súbor
    tk.Label(root, text="Výstupný Excel:").grid(row=1, column=0, padx=8, pady=8, sticky="w")
    entry_output = tk.Entry(root)
    entry_output.grid(row=1, column=1, padx=8, pady=8, sticky="we")
    btn_output = tk.Button(root, text="Uložiť ako…", command=choose_output)
    btn_output.grid(row=1, column=2, padx=8, pady=8)

    # Tlačidlo spustiť
    btn_run = tk.Button(root, text="Spustiť konverziu", command=run_conversion)
    btn_run.grid(row=2, column=0, columnspan=3, padx=8, pady=16)

    root.mainloop()


# ============================================================================
# CLI
# ============================================================================

def parse_args(argv: Sequence[str]) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="CSV → Excel konvertor (mapovanie stĺpcov + riadkov). Podporuje viacero vstupných CSV súborov."
    )
    parser.add_argument(
        "input_csv",
        type=Path,
        nargs="+",
        help="Cesta k vstupnému CSV súboru (môžete zadať viacero súborov)"
    )
    parser.add_argument(
        "output_excel",
        type=Path,
        nargs="?",
        default=Path("vystup.xlsx"),
        help="Kam uložiť Excel (predvolene 'vystup.xlsx')",
    )
    return parser.parse_args(argv)


def main(argv: Sequence[str] | None = None) -> int:
    print("▶ Spúšťam program…")
    argv = argv if argv is not None else sys.argv[1:]

    # Ak sú argumenty → bež ako CLI, inak spusti GUI
    if argv:
        args = parse_args(argv)
        try:
            convert_csv_to_excel(args.input_csv, args.output_excel)
        except Exception as exc:
            print("💥 CHYBA:", exc, file=sys.stderr)
            return 1
        print("✅ Program skončil úspešne")
        return 0
    else:
        # bez argumentov spustíme okno
        run_gui()
        return 0


if __name__ == "__main__":
    raise SystemExit(main())
