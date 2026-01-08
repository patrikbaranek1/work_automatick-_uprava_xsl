from __future__ import annotations

import argparse
import datetime
import gc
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
    import threading
except ImportError:
    tk = None
    END = None  # type: ignore
    threading = None  # type: ignore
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
    
    # NotSpecifiedUpPrice – pre výpočet (aFRR)_Average_Up_Standard
    "NotSpecifiedUpPrice": ["notspecifiedupprice", "not specified up price", "not_specified_up_price", "notspecifiedupprice(mw/isp)", "NotSpecifiedUpPrice"],
    
    # NotSpecifiedDownPrice – pre výpočet (aFRR)_Average_down_Standard
    "NotSpecifiedDownPrice": ["notspecifieddownprice", "not specified down price", "not_specified_down_price", "notspecifieddownprice(mw/isp)", "NotSpecifiedDownPrice"],
    
    # GenerationUpPrice – pre výpočet (aFRR)_Marginal_Up_Standard
    "GenerationUpPrice": ["generationupprice", "generation up price", "generation_up_price", "generationupprice(mw/isp)", "GenerationUpPrice"],
    
    # GenerationDownPrice – pre výpočet (aFRR)_Marginal_Down_Standard
    "GenerationDownPrice": ["generationdownprice", "generation down price", "generation_down_price", "generationdownprice(mw/isp)", "GenerationDownPrice"],
    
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
    "mFRR+_Up_Volume(MW)_Specific",
    "mFRR+_Up_Price(MW/ISP)_Specific",
    "mFRR-_down_Volume(MW)_Standard",
    "mFRR-_down_Price(MW/ISP)_Standard",
    "mFRR+_up_Volume(MW)_Standard",
    "mFRR+_up_Price(MW/ISP)_Standard",
    # PRIDAJ TU ĎALŠIE STĹPCE V PORADÍ, AKO ICH CHCEŠ VO VÝSTUPE
]

# Ktoré "logické" polia používame na filtrovanie riadkov
FIELD_COLUMN_CANDIDATES: Mapping[str, Sequence[str]] = {
    "AreaCode": ["areacode", "area code"],
    "AreaMapCode": ["areamapcode", "area map code", "area"],
    "MapCode": ["mapcode", "map code", "map_code"],
    "ResolutionCode": ["resolutioncode", "resolution code", "resolution"],
    "ReserveType": ["reserve type", "reservetype", "reserve_type"],
    "TimeHorizon": ["timehorizon", "time horizon", "time_horizon"],
    "Direction": ["direction"],
    "TypeOfProduct": ["typeofproduct", "type of product", "type_of_product", "product type"],
    "ReserveSource": ["reservesource", "reserve source", "reserve_source"],
    "PriceType": ["pricetype", "price type", "price_type"],
}

ROW_VALUE_MAPPING: Mapping[str, Mapping[str, Sequence[str]]] = {
    "AreaCode": {
        "10YCZ-CEPS-----N": ["10ycz-ceps-----n"],
    },
    "AreaMapCode": {
        "CZ": ["cz", "cze"],
        "SK": ["sk", "svk"],
        "PL": ["pl", "pol"],
        "DE_TenneT_GER": ["de_tennet_ger", "de tennet ger", "tennet_ger", "tennet ger"],
    },
    "MapCode": {
        "DE_TenneT_GER": ["de_tennet_ger", "de tennet ger", "tennet_ger", "tennet ger"],
    },
    "ReserveType": {
        "aFRR": ["afrr", "a frr", "automatic frr", "automatic frequency restoration reserve (afrr)"],
        "mFRR": ["mfrr", "m frr", "manual frr"],
        "mFRR SA": ["mfrr sa", "mfrr_sa", "manual frequency restoration reserve scheduled activation (mfrr sa)", "manual frequency restoration reserve scheduled activation"],
        "mFRR DA": ["mfrr da", "mfrr_da", "mfrrda", "manual frequency restoration reserve direct activation (mfrr da)", "manual frequency restoration reserve direct activation", "Manual Frequency Restoration Reserve Direct Activation (mFRR DA)", "Manual Frequency Restoration Reserve direct activation (mFRR DA)", "manual frequency restoration reserve direct aactivation (mfrr da)", "Manual Frequency Restoration Reserve direct aactivation (mFRR DA)"],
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
        "Standard": ["standard"],
        "Local": ["local"],
        "NotSpecified": ["notspecified", "not specified", "not_specified"],
    },
    "ReserveSource": {
        "Mixed": ["mixed"],
        "Generation": ["generation", "gen"],
        "AVERAGE": ["average", "avg"],
        "CBMP": ["cbmp"],
        "MARGINAL": ["marginal", "marg"],
    },
    "ResolutionCode": {
        "PT60M": ["pt60m", "pt60m", "pt60"],
        "PT15M": ["pt15m", "pt15m", "pt15"],
    },
    "PriceType": {
        "AVERAGE": ["average", "avg"],
        "MARGINAL": ["marginal", "marg"],
        "CBMP": ["cbmp"],
        "Down": ["down"],
    },
    "ReserveType": {
        "aFRR": ["afrr", "a frr", "automatic frr", "automatic frequency restoration reserve (afrr)"],
        "mFRR": ["mfrr", "m frr", "manual frr", "manual frequency restoration reserve (mfrr)"],
    },
}

ROW_RULES: Mapping[str, Mapping[str, Sequence[str]]] = {
    "Analýza": {},  # Prázdny hárok bez stĺpcov
    "CZ_PT60M": {
        "AreaCode": ["10YCZ-CEPS-----N"],
    },
    "CZ_PT15M": {
        "AreaCode": ["10YCZ-CEPS-----N"],
    },
    "DE_50Hertz_PT15M": {
        "AreaCode": ["10YDE-VE-------2"],
    },
    "DE_Amprion_PT15M": {
        "AreaCode": ["10YDE-RWENET---I", "10Y1001C--00002H"],
    },
    "DE_TenneT_GER_PT15M": {
        "AreaMapCode": ["DE_TenneT_GER"],
        "MapCode": ["DE_TenneT_GER"],
    },
    "DE_TransnetBW_PT15M": {
        "AreaCode": ["10YDE-ENBW-----N"],
    },
    "AT_PT15M": {
        "AreaCode": ["10YAT-APG------L"],
    },
    "HR_PT15M": {
        "AreaCode": ["10YHR-HEP------M"],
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

    # Špeciálna logika pre DE_TenneT_GER_PT15M - AreaMapCode a MapCode používajú OR logiku
    if sheet_name == "DE_TenneT_GER_PT15M" and "AreaMapCode" in rule and "MapCode" in rule:
        # Pre AreaMapCode a MapCode použijeme OR logiku
        areamapcode_col = get_field_column(df, "AreaMapCode")
        areamapcode_allowed = set(expand_allowed_values("AreaMapCode", rule["AreaMapCode"]))
        areamapcode_norm = df[areamapcode_col].astype(str).map(_normalize)
        areamapcode_mask = areamapcode_norm.isin(areamapcode_allowed)
        
        mapcode_col = get_field_column(df, "MapCode")
        mapcode_allowed = set(expand_allowed_values("MapCode", rule["MapCode"]))
        mapcode_norm = df[mapcode_col].astype(str).map(_normalize)
        mapcode_mask = mapcode_norm.isin(mapcode_allowed)
        
        # OR logika pre AreaMapCode a MapCode
        area_or_map_mask = areamapcode_mask | mapcode_mask
        before = int(mask.sum())
        mask &= area_or_map_mask
        after = int(mask.sum())
        
        print(f"   🔹 Field 'AreaMapCode' OR 'MapCode': povolené {rule['AreaMapCode']} → {after} riadkov (pôvodne {before})")
        
        # Spracujeme ostatné polia normálne (AND logika)
        for field, logical_values in rule.items():
            if field in ["AreaMapCode", "MapCode"]:
                continue  # Už spracované
            col = get_field_column(df, field)
            allowed_norm_values = set(expand_allowed_values(field, logical_values))
            col_norm = df[col].astype(str).map(_normalize)
            field_mask = col_norm.isin(allowed_norm_values)

            before = int(mask.sum())
            mask &= field_mask
            after = int(mask.sum())

            print(f"   🔹 Field '{field}': povolené {logical_values} → {after} riadkov (pôvodne {before})")
    else:
        # Normálna logika pre ostatné hárky - všetky podmienky musia byť splnené (AND)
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
    """Vypočíta stĺpec 'mFRR+_Up_Volume(MW)_Specific' na základe podmienok:
    - TimeHorizon = 'Daily'
    - ReserveType = 'Manual Frequency Restoration Reserve (mFRR)'
    - TypeOfProduct = 'Specific'
    - ReserveSource = 'Mixed'
    - Direction = 'Up'
    Pre riadky, ktoré spĺňajú podmienky, použije hodnotu z Volume(MW), inak NA.
    """
    print("   🔹 Vypočítavam stĺpec 'mFRR+_Up_Volume(MW)_Specific'...")
    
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
        print(f"   ⚠️  Vytváram prázdny stĺpec 'mFRR+_Up_Volume(MW)_Specific'")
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


def calculate_mfrr_down_volume_standard(df: pd.DataFrame) -> pd.Series:
    """Vypočíta stĺpec 'mFRR+_down_Volume(MW)_Standard' na základe podmienok:
    - TimeHorizon = 'Daily'
    - ReserveType = 'Manual Frequency Restoration Reserve (mFRR)'
    - TypeOfProduct = 'Standard'
    - ReserveSource = 'Mixed'
    - Direction = 'Down'
    Pre riadky, ktoré spĺňajú podmienky, použije hodnotu z Volume(MW), inak NA.
    """
    print("   🔹 Vypočítavam stĺpec 'mFRR+_down_Volume(MW)_Standard'...")
    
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
        print(f"   ⚠️  Vytváram prázdny stĺpec 'mFRR+_down_Volume(MW)_Standard'")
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
    
    typeofproduct_allowed = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
    typeofproduct_mask = df[typeofproduct_col].astype(str).map(_normalize).isin(typeofproduct_allowed)
    typeofproduct_count = typeofproduct_mask.sum()
    print(f"   📋 TypeOfProduct='Standard': {typeofproduct_count} riadkov ({typeofproduct_count/total_rows*100:.1f}%)")
    
    reservesource_allowed = set(expand_allowed_values("ReserveSource", ["Mixed"]))
    reservesource_mask = df[reservesource_col].astype(str).map(_normalize).isin(reservesource_allowed)
    reservesource_count = reservesource_mask.sum()
    print(f"   📋 ReserveSource='Mixed': {reservesource_count} riadkov ({reservesource_count/total_rows*100:.1f}%)")
    
    direction_allowed = set(expand_allowed_values("Direction", ["Down"]))
    direction_mask = df[direction_col].astype(str).map(_normalize).isin(direction_allowed)
    direction_count = direction_mask.sum()
    print(f"   📋 Direction='Down': {direction_count} riadkov ({direction_count/total_rows*100:.1f}%)")
    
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
        print(f"      - TypeOfProduct='Standard': {typeofproduct_count} riadkov")
        print(f"      - ReserveSource='Mixed': {reservesource_count} riadkov")
        print(f"      - Direction='Down': {direction_count} riadkov")
        if timehorizon_count == 0:
            unique_timehorizons = df[timehorizon_col].unique()[:5]
            print(f"      ⚠️  TimeHorizon neobsahuje 'Daily'. Nájdené hodnoty: {list(unique_timehorizons)}")
        if reservetype_count == 0:
            unique_reservetypes = df[reservetype_col].unique()[:5]
            print(f"      ⚠️  ReserveType neobsahuje 'mFRR'. Nájdené hodnoty: {list(unique_reservetypes)}")
        if typeofproduct_count == 0:
            unique_typeofproducts = df[typeofproduct_col].unique()[:5]
            print(f"      ⚠️  TypeOfProduct neobsahuje 'Standard'. Nájdené hodnoty: {list(unique_typeofproducts)}")
        if reservesource_count == 0:
            unique_reservesources = df[reservesource_col].unique()[:5]
            print(f"      ⚠️  ReserveSource neobsahuje 'Mixed'. Nájdené hodnoty: {list(unique_reservesources)}")
        if direction_count == 0:
            unique_directions = df[direction_col].unique()[:5]
            print(f"      ⚠️  Direction neobsahuje 'Down'. Nájdené hodnoty: {list(unique_directions)}")
    
    return result


def calculate_mfrr_up_volume_standard(df: pd.DataFrame) -> pd.Series:
    """Vypočíta stĺpec 'mFRR+_up_Volume(MW)_Standard' na základe podmienok:
    - TimeHorizon = 'Daily'
    - ReserveType = 'Manual Frequency Restoration Reserve (mFRR)'
    - TypeOfProduct = 'Standard'
    - ReserveSource = 'Mixed'
    - Direction = 'Up'
    Pre riadky, ktoré spĺňajú podmienky, použije hodnotu z Volume(MW), inak NA.
    """
    print("   🔹 Vypočítavam stĺpec 'mFRR+_up_Volume(MW)_Standard'...")
    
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
        print(f"   ⚠️  Vytváram prázdny stĺpec 'mFRR+_up_Volume(MW)_Standard'")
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
    
    typeofproduct_allowed = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
    typeofproduct_mask = df[typeofproduct_col].astype(str).map(_normalize).isin(typeofproduct_allowed)
    typeofproduct_count = typeofproduct_mask.sum()
    print(f"   📋 TypeOfProduct='Standard': {typeofproduct_count} riadkov ({typeofproduct_count/total_rows*100:.1f}%)")
    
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
        print(f"      - TypeOfProduct='Standard': {typeofproduct_count} riadkov")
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
            print(f"      ⚠️  TypeOfProduct neobsahuje 'Standard'. Nájdené hodnoty: {list(unique_typeofproducts)}")
        if reservesource_count == 0:
            unique_reservesources = df[reservesource_col].unique()[:5]
            print(f"      ⚠️  ReserveSource neobsahuje 'Mixed'. Nájdené hodnoty: {list(unique_reservesources)}")
        if direction_count == 0:
            unique_directions = df[direction_col].unique()[:5]
            print(f"      ⚠️  Direction neobsahuje 'Up'. Nájdené hodnoty: {list(unique_directions)}")
    
    return result


def calculate_mfrr_up_price_standard(df: pd.DataFrame) -> pd.Series:
    """Vypočíta stĺpec 'mFRR+_up_Price(MW/ISP)_Standard' na základe podmienok:
    - TimeHorizon = 'Daily'
    - ReserveType = 'Manual Frequency Restoration Reserve (mFRR)'
    - TypeOfProduct = 'Standard'
    - ReserveSource = 'Mixed'
    - Direction = 'Up'
    Pre riadky, ktoré spĺňajú podmienky, použije hodnotu z Price(MW/ISP), inak NA.
    """
    print("   🔹 Vypočítavam stĺpec 'mFRR+_up_Price(MW/ISP)_Standard'...")
    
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
        print(f"   ⚠️  Vytváram prázdny stĺpec 'mFRR+_up_Price(MW/ISP)_Standard'")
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
    
    typeofproduct_allowed = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
    typeofproduct_mask = df[typeofproduct_col].astype(str).map(_normalize).isin(typeofproduct_allowed)
    typeofproduct_count = typeofproduct_mask.sum()
    print(f"   📋 TypeOfProduct='Standard': {typeofproduct_count} riadkov ({typeofproduct_count/total_rows*100:.1f}%)")
    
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
        print(f"      - TypeOfProduct='Standard': {typeofproduct_count} riadkov")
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
            print(f"      ⚠️  TypeOfProduct neobsahuje 'Standard'. Nájdené hodnoty: {list(unique_typeofproducts)}")
        if reservesource_count == 0:
            unique_reservesources = df[reservesource_col].unique()[:5]
            print(f"      ⚠️  ReserveSource neobsahuje 'Mixed'. Nájdené hodnoty: {list(unique_reservesources)}")
        if direction_count == 0:
            unique_directions = df[direction_col].unique()[:5]
            print(f"      ⚠️  Direction neobsahuje 'Up'. Nájdené hodnoty: {list(unique_directions)}")
    
    return result


def calculate_mfrr_down_price_standard(df: pd.DataFrame) -> pd.Series:
    """Vypočíta stĺpec 'mFRR+_down_Price(MW/ISP)_Standard' na základe podmienok:
    - TimeHorizon = 'Daily'
    - ReserveType = 'Manual Frequency Restoration Reserve (mFRR)'
    - TypeOfProduct = 'Standard'
    - ReserveSource = 'Mixed'
    - Direction = 'Down'
    Pre riadky, ktoré spĺňajú podmienky, použije hodnotu z Price(MW/ISP), inak NA.
    """
    print("   🔹 Vypočítavam stĺpec 'mFRR+_down_Price(MW/ISP)_Standard'...")
    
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
        print(f"   ⚠️  Vytváram prázdny stĺpec 'mFRR+_down_Price(MW/ISP)_Standard'")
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
    
    typeofproduct_allowed = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
    typeofproduct_mask = df[typeofproduct_col].astype(str).map(_normalize).isin(typeofproduct_allowed)
    typeofproduct_count = typeofproduct_mask.sum()
    print(f"   📋 TypeOfProduct='Standard': {typeofproduct_count} riadkov ({typeofproduct_count/total_rows*100:.1f}%)")
    
    reservesource_allowed = set(expand_allowed_values("ReserveSource", ["Mixed"]))
    reservesource_mask = df[reservesource_col].astype(str).map(_normalize).isin(reservesource_allowed)
    reservesource_count = reservesource_mask.sum()
    print(f"   📋 ReserveSource='Mixed': {reservesource_count} riadkov ({reservesource_count/total_rows*100:.1f}%)")
    
    direction_allowed = set(expand_allowed_values("Direction", ["Down"]))
    direction_mask = df[direction_col].astype(str).map(_normalize).isin(direction_allowed)
    direction_count = direction_mask.sum()
    print(f"   📋 Direction='Down': {direction_count} riadkov ({direction_count/total_rows*100:.1f}%)")
    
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
        print(f"      - TypeOfProduct='Standard': {typeofproduct_count} riadkov")
        print(f"      - ReserveSource='Mixed': {reservesource_count} riadkov")
        print(f"      - Direction='Down': {direction_count} riadkov")
        if timehorizon_count == 0:
            unique_timehorizons = df[timehorizon_col].unique()[:5]
            print(f"      ⚠️  TimeHorizon neobsahuje 'Daily'. Nájdené hodnoty: {list(unique_timehorizons)}")
        if reservetype_count == 0:
            unique_reservetypes = df[reservetype_col].unique()[:5]
            print(f"      ⚠️  ReserveType neobsahuje 'mFRR'. Nájdené hodnoty: {list(unique_reservetypes)}")
        if typeofproduct_count == 0:
            unique_typeofproducts = df[typeofproduct_col].unique()[:5]
            print(f"      ⚠️  TypeOfProduct neobsahuje 'Standard'. Nájdené hodnoty: {list(unique_typeofproducts)}")
        if reservesource_count == 0:
            unique_reservesources = df[reservesource_col].unique()[:5]
            print(f"      ⚠️  ReserveSource neobsahuje 'Mixed'. Nájdené hodnoty: {list(unique_reservesources)}")
        if direction_count == 0:
            unique_directions = df[direction_col].unique()[:5]
            print(f"      ⚠️  Direction neobsahuje 'Down'. Nájdené hodnoty: {list(unique_directions)}")
    
    return result


def calculate_mfrr_down_price_specific(df: pd.DataFrame) -> pd.Series:
    """Vypočíta stĺpec 'mFRR+_Up_Price(MW/ISP)_Specific' na základe podmienok:
    - TimeHorizon = 'Daily'
    - ReserveType = 'Manual Frequency Restoration Reserve (mFRR)'
    - TypeOfProduct = 'Specific'
    - ReserveSource = 'Mixed'
    - Direction = 'Up'
    Pre riadky, ktoré spĺňajú podmienky, použije hodnotu z Price(MW/ISP), inak NA.
    """
    print("   🔹 Vypočítavam stĺpec 'mFRR+_Up_Price(MW/ISP)_Specific'...")
    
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
        print(f"   ⚠️  Vytváram prázdny stĺpec 'mFRR+_Up_Price(MW/ISP)_Specific'")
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


def calculate_afrr_average(df: pd.DataFrame) -> pd.Series:
    """Vypočíta stĺpec '(aFRR)_Average_Up_Standard' na základe podmienok:
    - TypeOfProduct = 'Standard'
    - PriceType = 'AVERAGE'
    - ReserveType = 'Automatic Frequency Restoration Reserve (aFRR)'
    Pre riadky, ktoré spĺňajú podmienky, použije hodnotu z NotSpecifiedUpPrice, inak NA.
    """
    print("   🔹 Vypočítavam stĺpec '(aFRR)_Average_Up_Standard'...")
    
    # Nájdeme potrebné stĺpce
    try:
        typeofproduct_col = find_column(df, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
        pricetype_col = find_column(df, FIELD_COLUMN_CANDIDATES["PriceType"])
        reservetype_col = find_column(df, FIELD_COLUMN_CANDIDATES["ReserveType"])
        price_col = find_column(df, COLUMN_MAPPING["NotSpecifiedUpPrice"])
        try:
            time_col = find_column(df, COLUMN_MAPPING["Čas"])
        except ValueError:
            time_col = None
    except ValueError as e:
        print(f"   ❌ CHYBA: Niektorý zo stĺpcov sa nenašiel: {e}")
        print(f"   ⚠️  Vytváram prázdny stĺpec '(aFRR)_Average_Up_Standard'")
        return pd.Series(pd.NA, index=df.index)
    
    total_rows = len(df)
    print(f"   📊 Celkový počet riadkov v dátach: {total_rows}")
    
    # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
    typeofproduct_allowed = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
    typeofproduct_mask = df[typeofproduct_col].astype(str).map(_normalize).isin(typeofproduct_allowed)
    typeofproduct_count = typeofproduct_mask.sum()
    print(f"   📋 TypeOfProduct='Standard': {typeofproduct_count} riadkov ({typeofproduct_count/total_rows*100:.1f}%)")
    
    pricetype_allowed = set(expand_allowed_values("PriceType", ["AVERAGE"]))
    pricetype_mask = df[pricetype_col].astype(str).map(_normalize).isin(pricetype_allowed)
    pricetype_count = pricetype_mask.sum()
    print(f"   📋 PriceType='AVERAGE': {pricetype_count} riadkov ({pricetype_count/total_rows*100:.1f}%)")
    
    reservetype_allowed = set(expand_allowed_values("ReserveType", ["aFRR"]))
    reservetype_norm = df[reservetype_col].astype(str).map(_normalize)
    reservetype_mask = reservetype_norm.isin(reservetype_allowed)
    reservetype_mask |= reservetype_norm.str.contains("automatic frequency restoration reserve", case=False, na=False)
    reservetype_count = reservetype_mask.sum()
    print(f"   📋 ReserveType='aFRR': {reservetype_count} riadkov ({reservetype_count/total_rows*100:.1f}%)")
    
    # Kombinovaná maska - všetky podmienky musia byť splnené
    combined_mask = typeofproduct_mask & pricetype_mask & reservetype_mask
    combined_count = combined_mask.sum()
    
    # Vytvoríme výsledný stĺpec
    result = pd.Series(pd.NA, index=df.index, dtype=object)
    
    # Pre riadky, ktoré spĺňajú podmienky, použijeme hodnotu z NotSpecifiedUpPrice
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
        print(f"      - TypeOfProduct='Standard': {typeofproduct_count} riadkov")
        print(f"      - PriceType='AVERAGE': {pricetype_count} riadkov")
        print(f"      - ReserveType='aFRR': {reservetype_count} riadkov")
        if typeofproduct_count == 0:
            unique_typeofproducts = df[typeofproduct_col].unique()[:5]
            print(f"      ⚠️  TypeOfProduct neobsahuje 'Standard'. Nájdené hodnoty: {list(unique_typeofproducts)}")
        if pricetype_count == 0:
            unique_pricetypes = df[pricetype_col].unique()[:5]
            print(f"      ⚠️  PriceType neobsahuje 'AVERAGE'. Nájdené hodnoty: {list(unique_pricetypes)}")
        if reservetype_count == 0:
            unique_reservetypes = df[reservetype_col].unique()[:5]
            print(f"      ⚠️  ReserveType neobsahuje 'aFRR'. Nájdené hodnoty: {list(unique_reservetypes)}")
    
    return result


def calculate_afrr_average_down(df: pd.DataFrame) -> pd.Series:
    """Vypočíta stĺpec '(aFRR)_Average_down_Standard' na základe podmienok:
    - TypeOfProduct = 'Standard'
    - PriceType = 'AVERAGE'
    - ReserveType = 'Automatic Frequency Restoration Reserve (aFRR)'
    Pre riadky, ktoré spĺňajú podmienky, použije hodnotu z NotSpecifiedDownPrice, inak NA.
    """
    print("   🔹 Vypočítavam stĺpec '(aFRR)_Average_down_Standard'...")
    
    # Nájdeme potrebné stĺpce
    try:
        typeofproduct_col = find_column(df, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
        pricetype_col = find_column(df, FIELD_COLUMN_CANDIDATES["PriceType"])
        reservetype_col = find_column(df, FIELD_COLUMN_CANDIDATES["ReserveType"])
        price_col = find_column(df, COLUMN_MAPPING["NotSpecifiedDownPrice"])
        try:
            time_col = find_column(df, COLUMN_MAPPING["Čas"])
        except ValueError:
            time_col = None
    except ValueError as e:
        print(f"   ❌ CHYBA: Niektorý zo stĺpcov sa nenašiel: {e}")
        print(f"   ⚠️  Vytváram prázdny stĺpec '(aFRR)_Average_down_Standard'")
        return pd.Series(pd.NA, index=df.index)
    
    total_rows = len(df)
    print(f"   📊 Celkový počet riadkov v dátach: {total_rows}")
    
    # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
    typeofproduct_allowed = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
    typeofproduct_mask = df[typeofproduct_col].astype(str).map(_normalize).isin(typeofproduct_allowed)
    typeofproduct_count = typeofproduct_mask.sum()
    print(f"   📋 TypeOfProduct='Standard': {typeofproduct_count} riadkov ({typeofproduct_count/total_rows*100:.1f}%)")
    
    pricetype_allowed = set(expand_allowed_values("PriceType", ["AVERAGE"]))
    pricetype_mask = df[pricetype_col].astype(str).map(_normalize).isin(pricetype_allowed)
    pricetype_count = pricetype_mask.sum()
    print(f"   📋 PriceType='AVERAGE': {pricetype_count} riadkov ({pricetype_count/total_rows*100:.1f}%)")
    
    reservetype_allowed = set(expand_allowed_values("ReserveType", ["aFRR"]))
    reservetype_norm = df[reservetype_col].astype(str).map(_normalize)
    reservetype_mask = reservetype_norm.isin(reservetype_allowed)
    reservetype_mask |= reservetype_norm.str.contains("automatic frequency restoration reserve", case=False, na=False)
    reservetype_count = reservetype_mask.sum()
    print(f"   📋 ReserveType='aFRR': {reservetype_count} riadkov ({reservetype_count/total_rows*100:.1f}%)")
    
    # Kombinovaná maska - všetky podmienky musia byť splnené
    combined_mask = typeofproduct_mask & pricetype_mask & reservetype_mask
    combined_count = combined_mask.sum()
    
    # Vytvoríme výsledný stĺpec
    result = pd.Series(pd.NA, index=df.index, dtype=object)
    
    # Pre riadky, ktoré spĺňajú podmienky, použijeme hodnotu z NotSpecifiedDownPrice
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
        print(f"      - TypeOfProduct='Standard': {typeofproduct_count} riadkov")
        print(f"      - PriceType='AVERAGE': {pricetype_count} riadkov")
        print(f"      - ReserveType='aFRR': {reservetype_count} riadkov")
        if typeofproduct_count == 0:
            unique_typeofproducts = df[typeofproduct_col].unique()[:5]
            print(f"      ⚠️  TypeOfProduct neobsahuje 'Standard'. Nájdené hodnoty: {list(unique_typeofproducts)}")
        if pricetype_count == 0:
            unique_pricetypes = df[pricetype_col].unique()[:5]
            print(f"      ⚠️  PriceType neobsahuje 'AVERAGE'. Nájdené hodnoty: {list(unique_pricetypes)}")
        if reservetype_count == 0:
            unique_reservetypes = df[reservetype_col].unique()[:5]
            print(f"      ⚠️  ReserveType neobsahuje 'aFRR'. Nájdené hodnoty: {list(unique_reservetypes)}")
    
    return result


def calculate_mfrr_average_up(df: pd.DataFrame) -> pd.Series:
    """Vypočíta stĺpec '(mFRR)_Marginal_Up' na základe podmienok:
    - TypeOfProduct = 'Specific'
    - PriceType = 'MARGINAL'
    - ReserveType = 'Manual Frequency Restoration Reserve (mFRR)'
    Pre riadky, ktoré spĺňajú podmienky, použije hodnotu z NotSpecifiedUpPrice, inak NA.
    """
    print("   🔹 Vypočítavam stĺpec '(mFRR)_Marginal_Up'...")
    
    # Nájdeme potrebné stĺpce
    try:
        typeofproduct_col = find_column(df, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
        pricetype_col = find_column(df, FIELD_COLUMN_CANDIDATES["PriceType"])
        reservetype_col = find_column(df, FIELD_COLUMN_CANDIDATES["ReserveType"])
        price_col = find_column(df, COLUMN_MAPPING["NotSpecifiedUpPrice"])
        try:
            time_col = find_column(df, COLUMN_MAPPING["Čas"])
        except ValueError:
            time_col = None
    except ValueError as e:
        print(f"   ❌ CHYBA: Niektorý zo stĺpcov sa nenašiel: {e}")
        print(f"   ⚠️  Vytváram prázdny stĺpec '(mFRR)_Marginal_Up'")
        return pd.Series(pd.NA, index=df.index)
    
    total_rows = len(df)
    print(f"   📊 Celkový počet riadkov v dátach: {total_rows}")
    
    # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
    typeofproduct_allowed = set(expand_allowed_values("TypeOfProduct", ["Specific"]))
    typeofproduct_mask = df[typeofproduct_col].astype(str).map(_normalize).isin(typeofproduct_allowed)
    typeofproduct_count = typeofproduct_mask.sum()
    print(f"   📋 TypeOfProduct='Specific': {typeofproduct_count} riadkov ({typeofproduct_count/total_rows*100:.1f}%)")
    
    pricetype_allowed = set(expand_allowed_values("PriceType", ["MARGINAL"]))
    pricetype_mask = df[pricetype_col].astype(str).map(_normalize).isin(pricetype_allowed)
    pricetype_count = pricetype_mask.sum()
    print(f"   📋 PriceType='MARGINAL': {pricetype_count} riadkov ({pricetype_count/total_rows*100:.1f}%)")
    
    reservetype_allowed = set(expand_allowed_values("ReserveType", ["mFRR"]))
    reservetype_norm = df[reservetype_col].astype(str).map(_normalize)
    reservetype_mask = reservetype_norm.isin(reservetype_allowed)
    reservetype_mask |= reservetype_norm.str.contains("manual frequency restoration reserve", case=False, na=False)
    reservetype_count = reservetype_mask.sum()
    print(f"   📋 ReserveType='mFRR': {reservetype_count} riadkov ({reservetype_count/total_rows*100:.1f}%)")
    
    # Kombinovaná maska - všetky podmienky musia byť splnené
    combined_mask = typeofproduct_mask & pricetype_mask & reservetype_mask
    combined_count = combined_mask.sum()
    
    # Vytvoríme výsledný stĺpec
    result = pd.Series(pd.NA, index=df.index, dtype=object)
    
    # Pre riadky, ktoré spĺňajú podmienky, použijeme hodnotu z NotSpecifiedUpPrice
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
        print(f"      - TypeOfProduct='Specific': {typeofproduct_count} riadkov")
        print(f"      - PriceType='MARGINAL': {pricetype_count} riadkov")
        print(f"      - ReserveType='mFRR': {reservetype_count} riadkov")
        if typeofproduct_count == 0:
            try:
                unique_typeofproducts = df[typeofproduct_col].unique()[:5]
                print(f"      ⚠️  TypeOfProduct neobsahuje 'Specific'. Nájdené hodnoty: {list(unique_typeofproducts)}")
            except Exception as e:
                print(f"      ⚠️  TypeOfProduct neobsahuje 'Specific'. Chyba pri zobrazovaní hodnôt: {e}")
        if pricetype_count == 0:
            try:
                unique_pricetypes = df[pricetype_col].unique()[:5]
                print(f"      ⚠️  PriceType neobsahuje 'MARGINAL'. Nájdené hodnoty: {list(unique_pricetypes)}")
            except Exception as e:
                print(f"      ⚠️  PriceType neobsahuje 'MARGINAL'. Chyba pri zobrazovaní hodnôt: {e}")
        if reservetype_count == 0:
            try:
                unique_reservetypes = df[reservetype_col].unique()[:5]
                print(f"      ⚠️  ReserveType neobsahuje 'mFRR'. Nájdené hodnoty: {list(unique_reservetypes)}")
            except Exception as e:
                print(f"      ⚠️  ReserveType neobsahuje 'mFRR'. Chyba pri zobrazovaní hodnôt: {e}")
    
    return result


def is_file_open(file_path: Path) -> bool:
    """Skontroluje, či je súbor otvorený (používaný iným procesom).
    
    Args:
        file_path: Cesta k súboru
        
    Returns:
        True ak je súbor otvorený, False inak
    """
    if not file_path.exists():
        return False
    
    try:
        # Skúsime otvoriť súbor na zápis
        test_file = file_path.open('r+b')
        test_file.close()
        return False  # Súbor nie je otvorený
    except PermissionError:
        return True  # Súbor je otvorený alebo nemáme oprávnenia
    except Exception:
        return False  # Iná chyba - predpokladáme, že nie je otvorený


def generate_alternative_filename(original_path: Path) -> Path:
    """Vygeneruje alternatívny názov súboru s časovou značkou.
    
    Args:
        original_path: Pôvodná cesta k súboru
        
    Returns:
        Nová cesta s časovou značkou v názve
    """
    from datetime import datetime
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    stem = original_path.stem
    suffix = original_path.suffix
    parent = original_path.parent
    new_name = f"{stem}_{timestamp}{suffix}"
    return parent / new_name


def save_error_to_file(error: Exception, output_excel: Path) -> None:
    """Uloží chybovú správu do txt súboru.
    
    Args:
        error: Výnimka, ktorá nastala
        output_excel: Cesta k výstupnému Excel súboru (pre určenie umiestnenia chybového súboru)
    """
    import traceback
    from datetime import datetime
    
    try:
        # Vytvoríme názov chybového súboru
        error_file = output_excel.parent / f"CHYBA_{output_excel.stem}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"
        
        # Získame detailnú chybovú správu
        error_msg = f"CHYBA PRI KONVERZII EXCEL SÚBORU\n"
        error_msg += f"{'=' * 80}\n\n"
        error_msg += f"Dátum a čas: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n"
        error_msg += f"Výstupný súbor: {output_excel}\n\n"
        error_msg += f"Typ chyby: {type(error).__name__}\n"
        error_msg += f"Chybová správa: {str(error)}\n\n"
        error_msg += f"Detailný stack trace:\n"
        error_msg += f"{'-' * 80}\n"
        error_msg += traceback.format_exc()
        error_msg += f"\n{'-' * 80}\n"
        
        # Uložíme do súboru
        with open(error_file, 'w', encoding='utf-8') as f:
            f.write(error_msg)
        
        print(f"\n❌ CHYBA bola uložená do súboru: {error_file}")
    except Exception as save_error:
        print(f"\n⚠️ Nepodarilo sa uložiť chybovú správu do súboru: {save_error}")
        print(f"Pôvodná chyba: {error}")


def expand_csv_paths(paths: Path | Sequence[Path]) -> List[Path]:
    """Rozšíri cesty na zoznam CSV súborov.
    
    Ak je cesta súbor, pridá ho do zoznamu.
    Ak je cesta priečinok, rekurzívne nájde všetky CSV súbory v ňom a podpriečinkoch.
    
    Args:
        paths: Jeden Path alebo zoznam Path objektov (môžu byť súbory alebo priečinky)
    
    Returns:
        Zoznam všetkých nájdených CSV súborov
    """
    if isinstance(paths, Path):
        paths_list = [paths]
    else:
        paths_list = list(paths)
    
    csv_files = []
    
    for path in paths_list:
        if not path.exists():
            raise FileNotFoundError(f"Cesta neexistuje: {path}")
        
        if path.is_file():
            # Je to súbor - skontrolujeme, či je CSV
            if path.suffix.lower() == '.csv':
                csv_files.append(path)
            else:
                print(f"⚠️  Preskakujem súbor (nie je CSV): {path}")
        elif path.is_dir():
            # Je to priečinok - rekurzívne nájdeme všetky CSV súbory
            print(f"🔍 Prehľadávam priečinok: {path}")
            found_csvs = sorted(path.rglob("*.csv"))
            if found_csvs:
                print(f"   ✅ Nájdené {len(found_csvs)} CSV súborov")
                csv_files.extend(found_csvs)
            else:
                print(f"   ⚠️  V priečinku neboli nájdené žiadne CSV súbory")
        else:
            raise ValueError(f"Cesta neukazuje na súbor ani priečinok: {path}")
    
    # Odstránime duplikáty (ak by sa nejaký súbor objavil viackrát)
    csv_files = list(dict.fromkeys(csv_files))
    
    return csv_files


def convert_csv_to_excel(input_csv: Path | Sequence[Path], output_excel: Path) -> None:
    """Konvertuje jeden alebo viacero CSV súborov do Excel formátu.
    
    Podporuje aj priečinky - automaticky nájde všetky CSV súbory v priečinku a podpriečinkoch.
    
    Args:
        input_csv: Jeden CSV súbor/priečinok (Path) alebo zoznam CSV súborov/priečinkov (Sequence[Path])
        output_excel: Výstupný Excel súbor
    """
    print("=" * 80)
    print("▶ ŠTART KONVERZIE")
    
    # Rozšírime cesty - ak je priečinok, nájdeme všetky CSV súbory rekurzívne
    input_files = expand_csv_paths(input_csv)
    
    if len(input_files) == 0:
        raise ValueError("Neboli nájdené žiadne CSV súbory")
    
    print(f"\n📄 Nájdené CSV súbory ({len(input_files)}):")
    for i, csv_file in enumerate(input_files, 1):
        print(f"   {i}. {csv_file}")
    print(f"📊 Výstupný Excel   : {output_excel}")

    # Spustíme časovač pre meranie času spracovania dát
    import time
    start_time = time.perf_counter()
    print(f"\n⏱️  ČASOVAČ: Začínam meranie času spracovania dát...")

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
    actual_output_excel = output_excel  # Pôvodný názov
    file_is_open = False
    
    if output_excel.exists():
        if not output_excel.is_file():
            raise ValueError(f"Výstupná cesta neukazuje na súbor: {output_excel}")
        # Skontrolujeme, či je súbor otvorený
        file_is_open = is_file_open(output_excel)
        
        if file_is_open:
            # Súbor je otvorený - uložíme pod iným názvom
            actual_output_excel = generate_alternative_filename(output_excel)
            print(f"\n⚠️  VÝSTUPNÝ SÚBOR JE OTVORENÝ!")
            print(f"   Pôvodný názov: {output_excel}")
            print(f"   Ukladám pod názvom: {actual_output_excel}")
        else:
            # Súbor nie je otvorený - použijeme pôvodný názov
            try:
                test_file = output_excel.open('r+b')
                test_file.close()
            except PermissionError:
                # Ak nemáme oprávnenia, skúsime alternatívny názov
                actual_output_excel = generate_alternative_filename(output_excel)
                print(f"\n⚠️  NEMÁTE OPRÁVNENIA NA ZÁPIS DO PÔVODNÉHO SÚBORU!")
                print(f"   Pôvodný názov: {output_excel}")
                print(f"   Ukladám pod názvom: {actual_output_excel}")
                file_is_open = True
    
    print("\n👉 Vytváram ExcelWriter…")

    # Sledovanie názvov hárkov pre detekciu duplicít
    used_sheet_names: Dict[str, int] = {}

    try:
        with pd.ExcelWriter(actual_output_excel, engine="openpyxl") as writer:
            for sheet_name, rule in ROW_RULES.items():
                # Ak je rule prázdny (pre prázdny hárok), vytvoríme úplne prázdny DataFrame
                if not rule:
                    print(f"\n{'=' * 60}")
                    print(f"➡️ Vytváram prázdny hárok: '{sheet_name}' (bez stĺpcov)")
                    df_sheet = pd.DataFrame()  # Úplne prázdny DataFrame bez stĺpcov
                else:
                    # Automaticky pridáme filtrovanie podľa ResolutionCode na základe názvu hárku
                    rule_copy = dict(rule)  # Vytvoríme kópiu, aby sme nemodifikovali originál
                    if "PT60M" in sheet_name:
                        rule_copy["ResolutionCode"] = ["PT60M"]
                        print(f"   📌 Automaticky pridávané filtrovanie: ResolutionCode = PT60M")
                    elif "PT15M" in sheet_name:
                        rule_copy["ResolutionCode"] = ["PT15M"]
                        print(f"   📌 Automaticky pridávané filtrovanie: ResolutionCode = PT15M")
                    
                    df_sheet = filter_df_for_rule(df, sheet_name, rule_copy)
                
                # Pre prázdny hárok preskočíme spracovanie, ale vytvoríme ho
                if df_sheet.empty and not rule:
                    # Pre prázdny hárok vytvoríme DataFrame bez stĺpcov
                    pass  # df_sheet je už prázdny DataFrame
                elif df_sheet.empty:
                    print(f"   ⚠️ Hárok '{sheet_name}': žiadne riadky, preskakujem.")
                    continue

                # Pre prázdny hárok preskočíme všetko spracovanie a vytvoríme len prázdny hárok
                if not rule:
                    # Excel potrebuje aspoň jednu bunku - vytvoríme hárok s jedným prázdnym stĺpcom a jedným riadkom
                    ordered = pd.DataFrame({"": [""]})  # Prázdny hárok s jedným stĺpcom a jedným prázdnym riadkom
                elif sheet_name == "DE_Amprion_PT15M":
                    # Špeciálna logika pre hárok DE_Amprion_PT15M - len 3 základné stĺpce
                    print(f"   📋 Hárok {sheet_name}: vytváram 3 základné stĺpce (Čas, AreaCode, ResolutionCode)")
                    
                    # Mapovanie stĺpcov
                    column_map = map_columns(df_sheet.columns)
                    renamed = df_sheet.rename(columns=column_map)
                    
                    # Vytvoríme nový DataFrame len s 3 stĺpcami
                    result_df = pd.DataFrame(index=df_sheet.index)
                    
                    # 1. Stĺpec Čas - z ISP(UTC)
                    if "Čas" in renamed.columns:
                        result_df["Čas"] = renamed["Čas"]
                    else:
                        # Ak sa nenašiel, skúsime nájsť ISP(UTC) stĺpec priamo
                        try:
                            isp_col = find_column(df_sheet, COLUMN_MAPPING["Čas"])
                            result_df["Čas"] = df_sheet[isp_col]
                        except ValueError:
                            print(f"   ⚠️ Stĺpec ISP(UTC) sa nenašiel, vytváram prázdny stĺpec Čas")
                            result_df["Čas"] = pd.NA
                    
                    # 2. Stĺpec AreaCode - už filtrované
                    if "AreaCode" in renamed.columns:
                        result_df["AreaCode"] = renamed["AreaCode"]
                    else:
                        # Ak sa nenašiel, skúsime nájsť AreaCode stĺpec priamo
                        try:
                            areacode_col = find_column(df_sheet, COLUMN_MAPPING["AreaCode"])
                            result_df["AreaCode"] = df_sheet[areacode_col]
                        except ValueError:
                            print(f"   ⚠️ Stĺpec AreaCode sa nenašiel, vytváram prázdny stĺpec AreaCode")
                            result_df["AreaCode"] = pd.NA
                    
                    # 3. Stĺpec ResolutionCode - konštantná hodnota "PT15M"
                    result_df["ResolutionCode"] = "PT15M"
                    
                    # 4. Stĺpec aFRR+_up_Volume(MW) - z Volume(MW) s filtrom
                    print(f"   🔹 Vypočítavam stĺpec 'aFRR+_up_Volume(MW)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        timehorizon_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
                        reservetype_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        direction_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        timehorizon_allowed = set(expand_allowed_values("TimeHorizon", ["Daily"]))
                        timehorizon_mask = df_sheet[timehorizon_col].astype(str).map(_normalize).isin(timehorizon_allowed)
                        
                        reservetype_allowed = set(expand_allowed_values("ReserveType", ["aFRR"]))
                        reservetype_norm = df_sheet[reservetype_col].astype(str).map(_normalize)
                        reservetype_mask = reservetype_norm.isin(reservetype_allowed)
                        reservetype_mask |= reservetype_norm.str.contains("automatic frequency restoration reserve", case=False, na=False)
                        
                        direction_allowed = set(expand_allowed_values("Direction", ["Up"]))
                        direction_mask = df_sheet[direction_col].astype(str).map(_normalize).isin(direction_allowed)
                        
                        reservesource_allowed = set(expand_allowed_values("ReserveSource", ["Generation"]))
                        reservesource_mask = df_sheet[reservesource_col].astype(str).map(_normalize).isin(reservesource_allowed)
                        
                        combined_mask = timehorizon_mask & reservetype_mask & direction_mask & reservesource_mask
                        combined_count = combined_mask.sum()
                        
                        result_volume = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask.any():
                            result_volume.loc[combined_mask] = df_sheet.loc[combined_mask, volume_col]
                            non_null_count = result_volume.loc[combined_mask].notna().sum()
                            print(f"   ✅ DOPLNENÉ Volume: {non_null_count} riadkov s hodnotami (z {combined_count} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["aFRR+_up_Volume(MW)"] = result_volume
                        
                        # Stĺpec aFRR+_up_Price(MW/ISP) - použijeme rovnakú masku
                        price_col = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        result_price = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask.any():
                            result_price.loc[combined_mask] = df_sheet.loc[combined_mask, price_col]
                            non_null_count = result_price.loc[combined_mask].notna().sum()
                            print(f"   ✅ DOPLNENÉ Price: {non_null_count} riadkov s hodnotami (z {combined_count} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["aFRR+_up_Price(MW/ISP)"] = result_price
                        
                        # Stĺpec aFRR-_down_Volume(MW) - s filtrom Direction = "Down"
                        print(f"   🔹 Vypočítavam stĺpec 'aFRR-_down_Volume(MW)' pre hárok {sheet_name}...")
                        direction_down_allowed = set(expand_allowed_values("Direction", ["Down"]))
                        direction_down_mask = df_sheet[direction_col].astype(str).map(_normalize).isin(direction_down_allowed)
                        
                        combined_mask_down = timehorizon_mask & reservetype_mask & direction_down_mask & reservesource_mask
                        combined_count_down = combined_mask_down.sum()
                        
                        result_volume_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_down.any():
                            result_volume_down.loc[combined_mask_down] = df_sheet.loc[combined_mask_down, volume_col]
                            non_null_count = result_volume_down.loc[combined_mask_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ Volume Down: {non_null_count} riadkov s hodnotami (z {combined_count_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Volume Down: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["aFRR-_down_Volume(MW)"] = result_volume_down
                        
                        # Stĺpec aFRR-_down_Price(MW/ISP) - použijeme rovnakú masku
                        result_price_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_down.any():
                            result_price_down.loc[combined_mask_down] = df_sheet.loc[combined_mask_down, price_col]
                            non_null_count = result_price_down.loc[combined_mask_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ Price Down: {non_null_count} riadkov s hodnotami (z {combined_count_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Price Down: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["aFRR-_down_Price(MW/ISP)"] = result_price_down
                        
                        # Stĺpec mFRR+_Up_Volume(MW) - s filtrom ReserveType = "mFRR" a Direction = "Up"
                        print(f"   🔹 Vypočítavam stĺpec 'mFRR+_Up_Volume(MW)' pre hárok {sheet_name}...")
                        reservetype_mfrr_allowed = set(expand_allowed_values("ReserveType", ["mFRR"]))
                        reservetype_mfrr_norm = df_sheet[reservetype_col].astype(str).map(_normalize)
                        reservetype_mfrr_mask = reservetype_mfrr_norm.isin(reservetype_mfrr_allowed)
                        reservetype_mfrr_mask |= reservetype_mfrr_norm.str.contains("manual frequency restoration reserve", case=False, na=False)
                        
                        direction_up_allowed = set(expand_allowed_values("Direction", ["Up"]))
                        direction_up_mask = df_sheet[direction_col].astype(str).map(_normalize).isin(direction_up_allowed)
                        
                        combined_mask_mfrr_up = timehorizon_mask & reservetype_mfrr_mask & direction_up_mask & reservesource_mask
                        combined_count_mfrr_up = combined_mask_mfrr_up.sum()
                        
                        result_volume_mfrr_up = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_up.any():
                            result_volume_mfrr_up.loc[combined_mask_mfrr_up] = df_sheet.loc[combined_mask_mfrr_up, volume_col]
                            non_null_count = result_volume_mfrr_up.loc[combined_mask_mfrr_up].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR Up Volume: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_up} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR Up Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR+_Up_Volume(MW)"] = result_volume_mfrr_up
                        
                        # Stĺpec mFRR+_Up_Price(MW/ISP) - použijeme rovnakú masku
                        result_price_mfrr_up = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_up.any():
                            result_price_mfrr_up.loc[combined_mask_mfrr_up] = df_sheet.loc[combined_mask_mfrr_up, price_col]
                            non_null_count = result_price_mfrr_up.loc[combined_mask_mfrr_up].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR Up Price: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_up} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR Up Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR+_Up_Price(MW/ISP)"] = result_price_mfrr_up
                        
                        # Stĺpec mFRR-_Down_Volume(MW) - s filtrom Direction = "Down"
                        print(f"   🔹 Vypočítavam stĺpec 'mFRR-_Down_Volume(MW)' pre hárok {sheet_name}...")
                        direction_down_mfrr_allowed = set(expand_allowed_values("Direction", ["Down"]))
                        direction_down_mfrr_mask = df_sheet[direction_col].astype(str).map(_normalize).isin(direction_down_mfrr_allowed)
                        
                        combined_mask_mfrr_down = timehorizon_mask & reservetype_mfrr_mask & direction_down_mfrr_mask & reservesource_mask
                        combined_count_mfrr_down = combined_mask_mfrr_down.sum()
                        
                        result_volume_mfrr_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_down.any():
                            result_volume_mfrr_down.loc[combined_mask_mfrr_down] = df_sheet.loc[combined_mask_mfrr_down, volume_col]
                            non_null_count = result_volume_mfrr_down.loc[combined_mask_mfrr_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR Down Volume: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR Down Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR-_Down_Volume(MW)"] = result_volume_mfrr_down
                        
                        # Stĺpec mFRR-_Down_Price(MW/ISP) - použijeme rovnakú masku
                        result_price_mfrr_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_down.any():
                            result_price_mfrr_down.loc[combined_mask_mfrr_down] = df_sheet.loc[combined_mask_mfrr_down, price_col]
                            non_null_count = result_price_mfrr_down.loc[combined_mask_mfrr_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR Down Price: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR Down Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR-_Down_Price(MW/ISP)"] = result_price_mfrr_down
                        
                        # Stĺpec (aFRR)_Average_Up_Standard - z NotSpecifiedUpPrice s filtrom
                        print(f"   🔹 Vypočítavam stĺpec '(aFRR)_Average_Up_Standard' pre hárok {sheet_name}...")
                        try:
                            # Nájdeme potrebné stĺpce
                            reservetype_col_avg = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                            typeofproduct_col_avg = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                            pricetype_col_avg = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["PriceType"])
                            price_col_avg = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedUpPrice"])
                            
                            # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                            total_rows = len(df_sheet)
                            print(f"   📊 Celkový počet riadkov v df_sheet: {total_rows}")
                            
                            reservetype_allowed = set(expand_allowed_values("ReserveType", ["aFRR"]))
                            reservetype_norm = df_sheet[reservetype_col_avg].astype(str).map(_normalize)
                            reservetype_mask = reservetype_norm.isin(reservetype_allowed)
                            reservetype_mask |= reservetype_norm.str.contains("automatic frequency restoration reserve", case=False, na=False)
                            reservetype_count = reservetype_mask.sum()
                            print(f"   📋 ReserveType='aFRR': {reservetype_count} riadkov ({reservetype_count/total_rows*100:.1f}%)")
                            if reservetype_count == 0:
                                unique_reservetypes = df_sheet[reservetype_col_avg].unique()[:10]
                                print(f"      ⚠️  Nájdené hodnoty ReserveType: {list(unique_reservetypes)}")
                            
                            typeofproduct_allowed = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                            typeofproduct_mask = df_sheet[typeofproduct_col_avg].astype(str).map(_normalize).isin(typeofproduct_allowed)
                            typeofproduct_count = typeofproduct_mask.sum()
                            print(f"   📋 TypeOfProduct='Standard': {typeofproduct_count} riadkov ({typeofproduct_count/total_rows*100:.1f}%)")
                            if typeofproduct_count == 0:
                                unique_typeofproducts = df_sheet[typeofproduct_col_avg].unique()[:10]
                                print(f"      ⚠️  Nájdené hodnoty TypeOfProduct: {list(unique_typeofproducts)}")
                            
                            pricetype_allowed = set(expand_allowed_values("PriceType", ["AVERAGE"]))
                            pricetype_mask = df_sheet[pricetype_col_avg].astype(str).map(_normalize).isin(pricetype_allowed)
                            pricetype_count = pricetype_mask.sum()
                            print(f"   📋 PriceType='AVERAGE': {pricetype_count} riadkov ({pricetype_count/total_rows*100:.1f}%)")
                            if pricetype_count == 0:
                                unique_pricetypes = df_sheet[pricetype_col_avg].unique()[:10]
                                print(f"      ⚠️  Nájdené hodnoty PriceType: {list(unique_pricetypes)}")
                            
                            combined_mask_avg = reservetype_mask & typeofproduct_mask & pricetype_mask
                            combined_count_avg = combined_mask_avg.sum()
                            print(f"   📋 Kombinovaná maska (všetky podmienky): {combined_count_avg} riadkov")
                            
                            result_avg = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                            if combined_mask_avg.any():
                                result_avg.loc[combined_mask_avg] = df_sheet.loc[combined_mask_avg, price_col_avg]
                                non_null_count = result_avg.loc[combined_mask_avg].notna().sum()
                                print(f"   ✅ DOPLNENÉ Average Up: {non_null_count} riadkov s hodnotami (z {combined_count_avg} spĺňajúcich podmienky)")
                                if non_null_count < combined_count_avg:
                                    print(f"      ⚠️  {combined_count_avg - non_null_count} riadkov má prázdnu hodnotu v NotSpecifiedUpPrice")
                            else:
                                print(f"   ⚠️ NEDOPLNENÉ Average Up: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                                print(f"   🔍 Diagnostika:")
                                print(f"      - ReserveType='aFRR': {reservetype_count} riadkov")
                                print(f"      - TypeOfProduct='Standard': {typeofproduct_count} riadkov")
                                print(f"      - PriceType='AVERAGE': {pricetype_count} riadkov")
                            
                            result_df["(aFRR)_Average_Up_Standard"] = result_avg
                            
                            # Stĺpec (aFRR)_Average_Down_Standard - použijeme rovnaké filtre, ale z NotSpecifiedDownPrice
                            price_col_avg_down = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedDownPrice"])
                            result_avg_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                            if combined_mask_avg.any():
                                result_avg_down.loc[combined_mask_avg] = df_sheet.loc[combined_mask_avg, price_col_avg_down]
                                non_null_count = result_avg_down.loc[combined_mask_avg].notna().sum()
                                print(f"   ✅ DOPLNENÉ Average Down: {non_null_count} riadkov s hodnotami (z {combined_count_avg} spĺňajúcich podmienky)")
                            else:
                                print(f"   ⚠️ NEDOPLNENÉ Average Down: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                            
                            result_df["(aFRR)_Average_Down_Standard"] = result_avg_down
                            
                            # Stĺpec (mFRR_SA)_CBMP_Up_Standard - z NotSpecifiedUpPrice s filtrom
                            print(f"   🔹 Vypočítavam stĺpec '(mFRR_SA)_CBMP_Up_Standard' pre hárok {sheet_name}...")
                            try:
                                # Nájdeme potrebné stĺpce
                                reservetype_col_mfrr_sa = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                                pricetype_col_mfrr_sa = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["PriceType"])
                                price_col_mfrr_sa = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedUpPrice"])
                                
                                # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                                reservetype_allowed = set(expand_allowed_values("ReserveType", ["mFRR SA"]))
                                reservetype_norm = df_sheet[reservetype_col_mfrr_sa].astype(str).map(_normalize)
                                reservetype_mask = reservetype_norm.isin(reservetype_allowed)
                                reservetype_mask |= reservetype_norm.str.contains("manual frequency restoration reserve scheduled activation", case=False, na=False)
                                
                                pricetype_allowed = set(expand_allowed_values("PriceType", ["CBMP"]))
                                pricetype_mask = df_sheet[pricetype_col_mfrr_sa].astype(str).map(_normalize).isin(pricetype_allowed)
                                
                                combined_mask_mfrr_sa = reservetype_mask & pricetype_mask
                                combined_count_mfrr_sa = combined_mask_mfrr_sa.sum()
                                
                                result_mfrr_sa = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                                if combined_mask_mfrr_sa.any():
                                    result_mfrr_sa.loc[combined_mask_mfrr_sa] = df_sheet.loc[combined_mask_mfrr_sa, price_col_mfrr_sa]
                                    non_null_count = result_mfrr_sa.loc[combined_mask_mfrr_sa].notna().sum()
                                    print(f"   ✅ DOPLNENÉ mFRR SA CBMP Up: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_sa} spĺňajúcich podmienky)")
                                else:
                                    print(f"   ⚠️ NEDOPLNENÉ mFRR SA CBMP Up: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                                
                                result_df["(mFRR_SA)_CBMP_Up_Standard"] = result_mfrr_sa
                                
                                # Stĺpec (mFRR_SA)_CBMP_Down_Standard - použijeme rovnaké filtre, ale z NotSpecifiedDownPrice
                                price_col_mfrr_sa_down = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedDownPrice"])
                                result_mfrr_sa_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                                if combined_mask_mfrr_sa.any():
                                    result_mfrr_sa_down.loc[combined_mask_mfrr_sa] = df_sheet.loc[combined_mask_mfrr_sa, price_col_mfrr_sa_down]
                                    non_null_count = result_mfrr_sa_down.loc[combined_mask_mfrr_sa].notna().sum()
                                    print(f"   ✅ DOPLNENÉ mFRR SA CBMP Down: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_sa} spĺňajúcich podmienky)")
                                else:
                                    print(f"   ⚠️ NEDOPLNENÉ mFRR SA CBMP Down: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                                
                                result_df["(mFRR_SA)_CBMP_Down_Standard"] = result_mfrr_sa_down
                                
                                # Stĺpec (mFRR_DA)_CBMP_Up_Standard - z NotSpecifiedUpPrice s filtrom
                                print(f"   🔹 Vypočítavam stĺpec '(mFRR_DA)_CBMP_Up_Standard' pre hárok {sheet_name}...")
                                try:
                                    # Nájdeme potrebné stĺpce
                                    reservetype_col_mfrr_da = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                                    pricetype_col_mfrr_da = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["PriceType"])
                                    price_col_mfrr_da = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedUpPrice"])
                                    
                                    # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                                    reservetype_allowed = set(expand_allowed_values("ReserveType", ["mFRR DA"]))
                                    reservetype_norm = df_sheet[reservetype_col_mfrr_da].astype(str).map(_normalize)
                                    reservetype_mask = reservetype_norm.isin(reservetype_allowed)
                                    reservetype_mask |= reservetype_norm.str.contains("manual frequency restoration reserve direct", case=False, na=False)
                                    reservetype_mask |= reservetype_norm.str.contains("mfrr da", case=False, na=False)
                                    
                                    pricetype_allowed = set(expand_allowed_values("PriceType", ["CBMP"]))
                                    pricetype_mask = df_sheet[pricetype_col_mfrr_da].astype(str).map(_normalize).isin(pricetype_allowed)
                                    
                                    combined_mask_mfrr_da = reservetype_mask & pricetype_mask
                                    combined_count_mfrr_da = combined_mask_mfrr_da.sum()
                                    
                                    result_mfrr_da = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                                    if combined_mask_mfrr_da.any():
                                        result_mfrr_da.loc[combined_mask_mfrr_da] = df_sheet.loc[combined_mask_mfrr_da, price_col_mfrr_da]
                                        non_null_count = result_mfrr_da.loc[combined_mask_mfrr_da].notna().sum()
                                        print(f"   ✅ DOPLNENÉ mFRR DA CBMP Up: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_da} spĺňajúcich podmienky)")
                                    else:
                                        print(f"   ⚠️ NEDOPLNENÉ mFRR DA CBMP Up: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                                    
                                    result_df["(mFRR_DA)_CBMP_Up_Standard"] = result_mfrr_da
                                except (ValueError, KeyError) as e:
                                    print(f"   ⚠️ CHYBA pri výpočte '(mFRR_DA)_CBMP_Up_Standard': {e}")
                                    print(f"   ⚠️ Vytváram prázdny stĺpec '(mFRR_DA)_CBMP_Up_Standard)'")
                                    result_df["(mFRR_DA)_CBMP_Up_Standard"] = pd.NA
                            except (ValueError, KeyError) as e:
                                print(f"   ⚠️ CHYBA pri výpočte '(mFRR_SA)_CBMP_Up_Standard' alebo '(mFRR_SA)_CBMP_Down_Standard': {e}")
                                print(f"   ⚠️ Vytváram prázdne stĺpce")
                                result_df["(mFRR_SA)_CBMP_Up_Standard"] = pd.NA
                                result_df["(mFRR_SA)_CBMP_Down_Standard"] = pd.NA
                                result_df["(mFRR_DA)_CBMP_Up_Standard"] = pd.NA
                        except (ValueError, KeyError) as e:
                            print(f"   ⚠️ CHYBA pri výpočte '(aFRR)_Average_Up_Standard' alebo '(aFRR)_Average_Down_Standard': {e}")
                            print(f"   ⚠️ Vytváram prázdne stĺpce")
                            result_df["(aFRR)_Average_Up_Standard"] = pd.NA
                            result_df["(aFRR)_Average_Down_Standard"] = pd.NA
                            result_df["(mFRR_SA)_CBMP_Up_Standard"] = pd.NA
                            result_df["(mFRR_SA)_CBMP_Down_Standard"] = pd.NA
                            result_df["(mFRR_DA)_CBMP_Up_Standard"] = pd.NA
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte stĺpcov: {e}")
                        print(f"   ⚠️ Vytváram prázdne stĺpce")
                        result_df["aFRR+_up_Volume(MW)"] = pd.NA
                        result_df["aFRR+_up_Price(MW/ISP)"] = pd.NA
                        result_df["aFRR-_down_Volume(MW)"] = pd.NA
                        result_df["aFRR-_down_Price(MW/ISP)"] = pd.NA
                        result_df["mFRR+_Up_Volume(MW)"] = pd.NA
                        result_df["mFRR+_Up_Price(MW/ISP)"] = pd.NA
                        result_df["mFRR-_Down_Volume(MW)"] = pd.NA
                        result_df["mFRR-_Down_Price(MW/ISP)"] = pd.NA
                        result_df["(aFRR)_Average_Up_Standard"] = pd.NA
                        result_df["(aFRR)_Average_Down_Standard"] = pd.NA
                        result_df["(mFRR_SA)_CBMP_Up_Standard"] = pd.NA
                        result_df["(mFRR_SA)_CBMP_Down_Standard"] = pd.NA
                        result_df["(mFRR_DA)_CBMP_Up_Standard"] = pd.NA
                    
                    ordered = result_df
                    columns_to_use = ["Čas", "AreaCode", "ResolutionCode", "aFRR+_up_Volume(MW)", "aFRR+_up_Price(MW/ISP)", "aFRR-_down_Volume(MW)", "aFRR-_down_Price(MW/ISP)", "mFRR+_Up_Volume(MW)", "mFRR+_Up_Price(MW/ISP)", "mFRR-_Down_Volume(MW)", "mFRR-_Down_Price(MW/ISP)", "(aFRR)_Average_Up_Standard", "(aFRR)_Average_Down_Standard", "(mFRR_SA)_CBMP_Up_Standard", "(mFRR_SA)_CBMP_Down_Standard", "(mFRR_DA)_CBMP_Up_Standard"]
                    
                    # Odstránime prázdne riadky PRED zoskupovaním - riadky kde je Čas prázdny
                    if "Čas" in ordered.columns:
                        before_filter = len(ordered)
                        # Odstránime riadky s prázdnym Časom
                        ordered = ordered[ordered["Čas"].notna()]
                        # Odstránime riadky kde je Čas prázdny string
                        ordered = ordered[ordered["Čas"].astype(str).str.strip() != ""]
                        # Odstránime riadky kde je Čas "nan" (ako string)
                        ordered = ordered[ordered["Čas"].astype(str).str.lower() != "nan"]
                        after_filter = len(ordered)
                        if after_filter < before_filter:
                            print(f"   🧹 Odstránené prázdne riadky (pred zoskupovaním): {before_filter} → {after_filter} riadkov")
                    
                    # Zoskupenie riadkov podľa času - ak majú rovnaký čas, zlúčime hodnoty
                    if "Čas" in ordered.columns and len(ordered) > 0:
                        print(f"   🔹 Zoskupujem riadky podľa času...")
                        before_count = len(ordered)
                        
                        # Vytvoríme dict pre agregáciu
                        agg_dict = {}
                        for col in ordered.columns:
                            if col == "Čas":
                                continue  # Čas je groupby kľúč
                            elif col == "aFRR+_up_Volume(MW)" or col == "aFRR-_down_Volume(MW)" or col == "mFRR+_Up_Volume(MW)":
                                # Pre Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "aFRR+_up_Price(MW/ISP)" or col == "aFRR-_down_Price(MW/ISP)" or col == "mFRR+_Up_Price(MW/ISP)" or col == "mFRR-_Down_Price(MW/ISP)" or col == "(aFRR)_Average_Up_Standard" or col == "(aFRR)_Average_Down_Standard" or col == "(mFRR_SA)_CBMP_Up_Standard" or col == "(mFRR_SA)_CBMP_Down_Standard" or col == "(mFRR_DA)_CBMP_Up_Standard":
                                # Pre Price použijeme first (prvá hodnota)
                                agg_dict[col] = 'first'
                            else:
                                # Pre všetky ostatné stĺpce vezmeme prvú hodnotu
                                agg_dict[col] = 'first'
                        
                        # Zoskupíme podľa času
                        grouped = ordered.groupby("Čas", as_index=False, sort=False).agg(agg_dict)
                        
                        after_count = len(grouped)
                        print(f"   ✅ Zoskupené: {before_count} riadkov → {after_count} riadkov (podľa času)")
                        
                        # Odstránime prázdne riadky - riadky kde je Čas prázdny alebo kde sú všetky hodnoty prázdne
                        if "Čas" in grouped.columns:
                            grouped = grouped[grouped["Čas"].notna()]
                            grouped = grouped[grouped["Čas"].astype(str).str.strip() != ""]
                            grouped = grouped[grouped["Čas"].astype(str).str.lower() != "nan"]
                        
                        final_count = len(grouped)
                        if final_count < after_count:
                            print(f"   🧹 Odstránené prázdne riadky: {after_count} → {final_count} riadkov")
                        
                        ordered = grouped
                elif sheet_name == "DE_50Hertz_PT15M":
                    # Špeciálna logika pre hárok DE_50Hertz_PT15M - len 3 stĺpce
                    print(f"   📋 Hárok {sheet_name}: vytváram len 3 stĺpce (Čas, AreaCode, ResolutionCode)")
                    
                    # Mapovanie stĺpcov
                    column_map = map_columns(df_sheet.columns)
                    renamed = df_sheet.rename(columns=column_map)
                    
                    # Vytvoríme nový DataFrame len s 3 stĺpcami
                    result_df = pd.DataFrame(index=df_sheet.index)
                    
                    # 1. Stĺpec Čas - z ISP(UTC)
                    if "Čas" in renamed.columns:
                        result_df["Čas"] = renamed["Čas"]
                    else:
                        # Ak sa nenašiel, skúsime nájsť ISP(UTC) stĺpec priamo
                        try:
                            isp_col = find_column(df_sheet, COLUMN_MAPPING["Čas"])
                            result_df["Čas"] = df_sheet[isp_col]
                        except ValueError:
                            print(f"   ⚠️ Stĺpec ISP(UTC) sa nenašiel, vytváram prázdny stĺpec Čas")
                            result_df["Čas"] = pd.NA
                    
                    # 2. Stĺpec AreaCode - už filtrované
                    if "AreaCode" in renamed.columns:
                        result_df["AreaCode"] = renamed["AreaCode"]
                    else:
                        # Ak sa nenašiel, skúsime nájsť AreaCode stĺpec priamo
                        try:
                            areacode_col = find_column(df_sheet, COLUMN_MAPPING["AreaCode"])
                            result_df["AreaCode"] = df_sheet[areacode_col]
                        except ValueError:
                            print(f"   ⚠️ Stĺpec AreaCode sa nenašiel, vytváram prázdny stĺpec AreaCode")
                            result_df["AreaCode"] = pd.NA
                    
                    # 3. Stĺpec ResolutionCode - konštantná hodnota "PT15M"
                    result_df["ResolutionCode"] = "PT15M"
                    
                    # 4. a 5. Stĺpce aFRR+_up_Volume(MW) a aFRR+_up_Price(MW/ISP) - s rovnakým filtrom
                    print(f"   🔹 Vypočítavam stĺpce 'aFRR+_up_Volume(MW)' a 'aFRR+_up_Price(MW/ISP)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        timehorizon_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
                        reservetype_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        direction_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        price_col = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky (rovnaká pre oba stĺpce)
                        timehorizon_allowed = set(expand_allowed_values("TimeHorizon", ["Daily"]))
                        timehorizon_mask = df_sheet[timehorizon_col].astype(str).map(_normalize).isin(timehorizon_allowed)
                        
                        reservetype_allowed = set(expand_allowed_values("ReserveType", ["aFRR"]))
                        reservetype_norm = df_sheet[reservetype_col].astype(str).map(_normalize)
                        reservetype_mask = reservetype_norm.isin(reservetype_allowed)
                        reservetype_mask |= reservetype_norm.str.contains("automatic frequency restoration reserve", case=False, na=False)
                        
                        direction_allowed = set(expand_allowed_values("Direction", ["Up"]))
                        direction_mask = df_sheet[direction_col].astype(str).map(_normalize).isin(direction_allowed)
                        
                        reservesource_allowed = set(expand_allowed_values("ReserveSource", ["Generation"]))
                        reservesource_mask = df_sheet[reservesource_col].astype(str).map(_normalize).isin(reservesource_allowed)
                        
                        combined_mask = timehorizon_mask & reservetype_mask & direction_mask & reservesource_mask
                        combined_count = combined_mask.sum()
                        
                        # Stĺpec aFRR+_up_Volume(MW)
                        result_volume = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask.any():
                            result_volume.loc[combined_mask] = df_sheet.loc[combined_mask, volume_col]
                            non_null_count = result_volume.loc[combined_mask].notna().sum()
                            print(f"   ✅ DOPLNENÉ Volume: {non_null_count} riadkov s hodnotami (z {combined_count} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["aFRR+_up_Volume(MW)"] = result_volume
                        
                        # Stĺpec aFRR+_up_Price(MW/ISP)
                        result_price = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask.any():
                            result_price.loc[combined_mask] = df_sheet.loc[combined_mask, price_col]
                            non_null_count = result_price.loc[combined_mask].notna().sum()
                            print(f"   ✅ DOPLNENÉ Price: {non_null_count} riadkov s hodnotami (z {combined_count} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["aFRR+_up_Price(MW/ISP)"] = result_price
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte stĺpcov: {e}")
                        print(f"   ⚠️ Vytváram prázdne stĺpce")
                        result_df["aFRR+_up_Volume(MW)"] = pd.NA
                        result_df["aFRR+_up_Price(MW/ISP)"] = pd.NA
                    
                    # 6. Stĺpec aFRR-_Down_Volume(MW) - z Volume(MW) s filtrom (Direction = Down)
                    print(f"   🔹 Vypočítavam stĺpec 'aFRR-_Down_Volume(MW)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce (musíme ich znovu nájsť, lebo sú v inom try bloku)
                        timehorizon_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
                        reservetype_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        direction_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col_down = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky (Direction = Down)
                        timehorizon_allowed = set(expand_allowed_values("TimeHorizon", ["Daily"]))
                        timehorizon_mask = df_sheet[timehorizon_col_down].astype(str).map(_normalize).isin(timehorizon_allowed)
                        
                        reservetype_allowed = set(expand_allowed_values("ReserveType", ["aFRR"]))
                        reservetype_norm = df_sheet[reservetype_col_down].astype(str).map(_normalize)
                        reservetype_mask = reservetype_norm.isin(reservetype_allowed)
                        reservetype_mask |= reservetype_norm.str.contains("automatic frequency restoration reserve", case=False, na=False)
                        
                        direction_allowed = set(expand_allowed_values("Direction", ["Down"]))
                        direction_mask = df_sheet[direction_col_down].astype(str).map(_normalize).isin(direction_allowed)
                        
                        reservesource_allowed = set(expand_allowed_values("ReserveSource", ["Generation"]))
                        reservesource_mask = df_sheet[reservesource_col_down].astype(str).map(_normalize).isin(reservesource_allowed)
                        
                        combined_mask_down = timehorizon_mask & reservetype_mask & direction_mask & reservesource_mask
                        combined_count_down = combined_mask_down.sum()
                        
                        result_volume_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_down.any():
                            result_volume_down.loc[combined_mask_down] = df_sheet.loc[combined_mask_down, volume_col_down]
                            non_null_count = result_volume_down.loc[combined_mask_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ Down Volume: {non_null_count} riadkov s hodnotami (z {combined_count_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Down Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["aFRR-_Down_Volume(MW)"] = result_volume_down
                        
                        # Stĺpec aFRR-_Down_Price(MW/ISP) - použijeme rovnakú masku
                        price_col_down = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        result_price_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_down.any():
                            result_price_down.loc[combined_mask_down] = df_sheet.loc[combined_mask_down, price_col_down]
                            non_null_count = result_price_down.loc[combined_mask_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ Down Price: {non_null_count} riadkov s hodnotami (z {combined_count_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Down Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["aFRR-_Down_Price(MW/ISP)"] = result_price_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'aFRR-_Down_Volume(MW)' alebo 'aFRR-_Down_Price(MW/ISP)': {e}")
                        print(f"   ⚠️ Vytváram prázdne stĺpce")
                        result_df["aFRR-_Down_Volume(MW)"] = pd.NA
                        result_df["aFRR-_Down_Price(MW/ISP)"] = pd.NA
                    
                    # 7. Stĺpec mFRR+_Up_Volume(MW) - z Volume(MW) s filtrom (ReserveType = mFRR, Direction = Up)
                    print(f"   🔹 Vypočítavam stĺpec 'mFRR+_Up_Volume(MW)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        timehorizon_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
                        reservetype_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        direction_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col_mfrr = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        timehorizon_allowed = set(expand_allowed_values("TimeHorizon", ["Daily"]))
                        timehorizon_mask = df_sheet[timehorizon_col_mfrr].astype(str).map(_normalize).isin(timehorizon_allowed)
                        
                        reservetype_allowed = set(expand_allowed_values("ReserveType", ["mFRR"]))
                        reservetype_norm = df_sheet[reservetype_col_mfrr].astype(str).map(_normalize)
                        reservetype_mask = reservetype_norm.isin(reservetype_allowed)
                        reservetype_mask |= reservetype_norm.str.contains("manual frequency restoration reserve", case=False, na=False)
                        
                        direction_allowed = set(expand_allowed_values("Direction", ["Up"]))
                        direction_mask = df_sheet[direction_col_mfrr].astype(str).map(_normalize).isin(direction_allowed)
                        
                        reservesource_allowed = set(expand_allowed_values("ReserveSource", ["Generation"]))
                        reservesource_mask = df_sheet[reservesource_col_mfrr].astype(str).map(_normalize).isin(reservesource_allowed)
                        
                        combined_mask_mfrr_up = timehorizon_mask & reservetype_mask & direction_mask & reservesource_mask
                        combined_count_mfrr_up = combined_mask_mfrr_up.sum()
                        
                        result_volume_mfrr_up = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_up.any():
                            result_volume_mfrr_up.loc[combined_mask_mfrr_up] = df_sheet.loc[combined_mask_mfrr_up, volume_col_mfrr]
                            non_null_count = result_volume_mfrr_up.loc[combined_mask_mfrr_up].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR Up Volume: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_up} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR Up Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR+_Up_Volume(MW)"] = result_volume_mfrr_up
                        
                        # Stĺpec mFRR+_Up_Price(MW/ISP) - použijeme rovnakú masku
                        price_col_mfrr_up = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        result_price_mfrr_up = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_up.any():
                            result_price_mfrr_up.loc[combined_mask_mfrr_up] = df_sheet.loc[combined_mask_mfrr_up, price_col_mfrr_up]
                            non_null_count = result_price_mfrr_up.loc[combined_mask_mfrr_up].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR Up Price: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_up} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR Up Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR+_Up_Price(MW/ISP)"] = result_price_mfrr_up
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'mFRR+_Up_Volume(MW)' alebo 'mFRR+_Up_Price(MW/ISP)': {e}")
                        print(f"   ⚠️ Vytváram prázdne stĺpce")
                        result_df["mFRR+_Up_Volume(MW)"] = pd.NA
                        result_df["mFRR+_Up_Price(MW/ISP)"] = pd.NA
                    
                    # 8. Stĺpec mFRR-_Down_Volume(MW) - z Volume(MW) s filtrom (ReserveType = mFRR, Direction = Down)
                    print(f"   🔹 Vypočítavam stĺpec 'mFRR-_Down_Volume(MW)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        timehorizon_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
                        reservetype_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        direction_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col_mfrr_down = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        timehorizon_allowed = set(expand_allowed_values("TimeHorizon", ["Daily"]))
                        timehorizon_mask = df_sheet[timehorizon_col_mfrr_down].astype(str).map(_normalize).isin(timehorizon_allowed)
                        
                        reservetype_allowed = set(expand_allowed_values("ReserveType", ["mFRR"]))
                        reservetype_norm = df_sheet[reservetype_col_mfrr_down].astype(str).map(_normalize)
                        reservetype_mask = reservetype_norm.isin(reservetype_allowed)
                        reservetype_mask |= reservetype_norm.str.contains("manual frequency restoration reserve", case=False, na=False)
                        
                        direction_allowed = set(expand_allowed_values("Direction", ["Down"]))
                        direction_mask = df_sheet[direction_col_mfrr_down].astype(str).map(_normalize).isin(direction_allowed)
                        
                        reservesource_allowed = set(expand_allowed_values("ReserveSource", ["Generation"]))
                        reservesource_mask = df_sheet[reservesource_col_mfrr_down].astype(str).map(_normalize).isin(reservesource_allowed)
                        
                        combined_mask_mfrr_down = timehorizon_mask & reservetype_mask & direction_mask & reservesource_mask
                        combined_count_mfrr_down = combined_mask_mfrr_down.sum()
                        
                        result_volume_mfrr_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_down.any():
                            result_volume_mfrr_down.loc[combined_mask_mfrr_down] = df_sheet.loc[combined_mask_mfrr_down, volume_col_mfrr_down]
                            non_null_count = result_volume_mfrr_down.loc[combined_mask_mfrr_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR Down Volume: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR Down Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR-_Down_Volume(MW)"] = result_volume_mfrr_down
                        
                        # Stĺpec mFRR-_Down_Price(MW/ISP) - použijeme rovnakú masku
                        price_col_mfrr_down = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        result_price_mfrr_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_down.any():
                            result_price_mfrr_down.loc[combined_mask_mfrr_down] = df_sheet.loc[combined_mask_mfrr_down, price_col_mfrr_down]
                            non_null_count = result_price_mfrr_down.loc[combined_mask_mfrr_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR Down Price: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR Down Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR-_Down_Price(MW/ISP)"] = result_price_mfrr_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'mFRR-_Down_Volume(MW)' alebo 'mFRR-_Down_Price(MW/ISP)': {e}")
                        print(f"   ⚠️ Vytváram prázdne stĺpce")
                        result_df["mFRR-_Down_Volume(MW)"] = pd.NA
                        result_df["mFRR-_Down_Price(MW/ISP)"] = pd.NA
                    
                    # 9. Stĺpec (aFRR)_Average_Up_Standard - z NotSpecifiedUpPrice s filtrom
                    print(f"   🔹 Vypočítavam stĺpec '(aFRR)_Average_Up_Standard' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        reservetype_col_avg = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_avg = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        pricetype_col_avg = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["PriceType"])
                        price_col_avg = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedUpPrice"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        reservetype_allowed = set(expand_allowed_values("ReserveType", ["aFRR"]))
                        reservetype_norm = df_sheet[reservetype_col_avg].astype(str).map(_normalize)
                        reservetype_mask = reservetype_norm.isin(reservetype_allowed)
                        reservetype_mask |= reservetype_norm.str.contains("automatic frequency restoration reserve", case=False, na=False)
                        
                        typeofproduct_allowed = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask = df_sheet[typeofproduct_col_avg].astype(str).map(_normalize).isin(typeofproduct_allowed)
                        
                        pricetype_allowed = set(expand_allowed_values("PriceType", ["AVERAGE"]))
                        pricetype_mask = df_sheet[pricetype_col_avg].astype(str).map(_normalize).isin(pricetype_allowed)
                        
                        combined_mask_avg = reservetype_mask & typeofproduct_mask & pricetype_mask
                        combined_count_avg = combined_mask_avg.sum()
                        
                        result_avg = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_avg.any():
                            result_avg.loc[combined_mask_avg] = df_sheet.loc[combined_mask_avg, price_col_avg]
                            non_null_count = result_avg.loc[combined_mask_avg].notna().sum()
                            print(f"   ✅ DOPLNENÉ Average Up: {non_null_count} riadkov s hodnotami (z {combined_count_avg} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Average Up: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["(aFRR)_Average_Up_Standard"] = result_avg
                        
                        # Stĺpec (aFRR)_Average_Down_Standard - použijeme rovnaké filtre, ale z NotSpecifiedDownPrice
                        price_col_avg_down = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedDownPrice"])
                        result_avg_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_avg.any():
                            result_avg_down.loc[combined_mask_avg] = df_sheet.loc[combined_mask_avg, price_col_avg_down]
                            non_null_count = result_avg_down.loc[combined_mask_avg].notna().sum()
                            print(f"   ✅ DOPLNENÉ Average Down: {non_null_count} riadkov s hodnotami (z {combined_count_avg} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Average Down: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["(aFRR)_Average_Down_Standard"] = result_avg_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(aFRR)_Average_Up_Standard' alebo '(aFRR)_Average_Down_Standard': {e}")
                        print(f"   ⚠️ Vytváram prázdne stĺpce")
                        result_df["(aFRR)_Average_Up_Standard"] = pd.NA
                        result_df["(aFRR)_Average_Down_Standard"] = pd.NA
                    
                    # 10. Stĺpec (mFRR_SA)_CBMP_Up_Standard - z NotSpecifiedUpPrice s filtrom
                    print(f"   🔹 Vypočítavam stĺpec '(mFRR_SA)_CBMP_Up_Standard' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        reservetype_col_mfrr_sa = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_mfrr_sa = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        pricetype_col_mfrr_sa = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["PriceType"])
                        price_col_mfrr_sa = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedUpPrice"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        reservetype_allowed = set(expand_allowed_values("ReserveType", ["mFRR SA"]))
                        reservetype_norm = df_sheet[reservetype_col_mfrr_sa].astype(str).map(_normalize)
                        reservetype_mask = reservetype_norm.isin(reservetype_allowed)
                        reservetype_mask |= reservetype_norm.str.contains("manual frequency restoration reserve scheduled activation", case=False, na=False)
                        
                        typeofproduct_allowed = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask = df_sheet[typeofproduct_col_mfrr_sa].astype(str).map(_normalize).isin(typeofproduct_allowed)
                        
                        pricetype_allowed = set(expand_allowed_values("PriceType", ["CBMP"]))
                        pricetype_mask = df_sheet[pricetype_col_mfrr_sa].astype(str).map(_normalize).isin(pricetype_allowed)
                        
                        combined_mask_mfrr_sa = reservetype_mask & typeofproduct_mask & pricetype_mask
                        combined_count_mfrr_sa = combined_mask_mfrr_sa.sum()
                        
                        result_mfrr_sa = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_sa.any():
                            result_mfrr_sa.loc[combined_mask_mfrr_sa] = df_sheet.loc[combined_mask_mfrr_sa, price_col_mfrr_sa]
                            non_null_count = result_mfrr_sa.loc[combined_mask_mfrr_sa].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR SA Average Up CBMP: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_sa} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR SA Average Up CBMP: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["(mFRR_SA)_CBMP_Up_Standard"] = result_mfrr_sa
                        
                        # Stĺpec (mFRR_SA)_CBMP_Down_Standard - použijeme rovnaké filtre, ale z NotSpecifiedDownPrice
                        price_col_mfrr_sa_down = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedDownPrice"])
                        result_mfrr_sa_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_sa.any():
                            result_mfrr_sa_down.loc[combined_mask_mfrr_sa] = df_sheet.loc[combined_mask_mfrr_sa, price_col_mfrr_sa_down]
                            non_null_count = result_mfrr_sa_down.loc[combined_mask_mfrr_sa].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR SA Average Down CBMP: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_sa} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR SA Average Down CBMP: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["(mFRR_SA)_CBMP_Down_Standard"] = result_mfrr_sa_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(mFRR_SA)_CBMP_Up_Standard' alebo '(mFRR_SA)_CBMP_Down_Standard': {e}")
                        print(f"   ⚠️ Vytváram prázdne stĺpce")
                        result_df["(mFRR_SA)_CBMP_Up_Standard"] = pd.NA
                        result_df["(mFRR_SA)_CBMP_Down_Standard"] = pd.NA
                    
                    # 11. Stĺpec (mFRR_DA)_CBMP_Up_Standard - z NotSpecifiedUpPrice s filtrom
                    print(f"   🔹 Vypočítavam stĺpec '(mFRR_DA)_CBMP_Up_Standard' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        reservetype_col_mfrr_da = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_mfrr_da = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        pricetype_col_mfrr_da = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["PriceType"])
                        price_col_mfrr_da = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedUpPrice"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        total_rows = len(df_sheet)
                        print(f"   📊 Celkový počet riadkov v df_sheet: {total_rows}")
                        
                        reservetype_allowed = set(expand_allowed_values("ReserveType", ["mFRR DA"]))
                        reservetype_norm = df_sheet[reservetype_col_mfrr_da].astype(str).map(_normalize)
                        reservetype_mask = reservetype_norm.isin(reservetype_allowed)
                        reservetype_mask |= reservetype_norm.str.contains("manual frequency restoration reserve direct activation (mfrr da)", case=False, na=False, regex=False)
                        # Oprava preklepu v dátach: "aactivation" namiesto "activation"
                        reservetype_mask |= reservetype_norm.str.contains("manual frequency restoration reserve direct aactivation (mfrr da)", case=False, na=False, regex=False)
                        # Všeobecnejší pattern pre mFRR DA
                        reservetype_mask |= reservetype_norm.str.contains("mfrr da", case=False, na=False, regex=False) & reservetype_norm.str.contains("direct", case=False, na=False, regex=False)
                        reservetype_count = reservetype_mask.sum()
                        print(f"   📋 ReserveType='mFRR DA': {reservetype_count} riadkov ({reservetype_count/total_rows*100:.1f}%)")
                        if reservetype_count == 0:
                            unique_reservetypes = df_sheet[reservetype_col_mfrr_da].unique()[:5]
                            print(f"      ⚠️  Nájdené hodnoty ReserveType: {list(unique_reservetypes)}")
                        
                        typeofproduct_allowed = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask = df_sheet[typeofproduct_col_mfrr_da].astype(str).map(_normalize).isin(typeofproduct_allowed)
                        typeofproduct_count = typeofproduct_mask.sum()
                        print(f"   📋 TypeOfProduct='Standard': {typeofproduct_count} riadkov ({typeofproduct_count/total_rows*100:.1f}%)")
                        if typeofproduct_count == 0:
                            unique_typeofproducts = df_sheet[typeofproduct_col_mfrr_da].unique()[:5]
                            print(f"      ⚠️  Nájdené hodnoty TypeOfProduct: {list(unique_typeofproducts)}")
                        
                        pricetype_allowed = set(expand_allowed_values("PriceType", ["CBMP"]))
                        pricetype_mask = df_sheet[pricetype_col_mfrr_da].astype(str).map(_normalize).isin(pricetype_allowed)
                        pricetype_count = pricetype_mask.sum()
                        print(f"   📋 PriceType='CBMP': {pricetype_count} riadkov ({pricetype_count/total_rows*100:.1f}%)")
                        if pricetype_count == 0:
                            unique_pricetypes = df_sheet[pricetype_col_mfrr_da].unique()[:5]
                            print(f"      ⚠️  Nájdené hodnoty PriceType: {list(unique_pricetypes)}")
                        
                        combined_mask_mfrr_da = reservetype_mask & typeofproduct_mask & pricetype_mask
                        combined_count_mfrr_da = combined_mask_mfrr_da.sum()
                        print(f"   📋 Kombinovaná maska (všetky podmienky): {combined_count_mfrr_da} riadkov")
                        
                        result_mfrr_da = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_da.any():
                            result_mfrr_da.loc[combined_mask_mfrr_da] = df_sheet.loc[combined_mask_mfrr_da, price_col_mfrr_da]
                            non_null_count = result_mfrr_da.loc[combined_mask_mfrr_da].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR DA CBMP Up: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_da} spĺňajúcich podmienky)")
                            if non_null_count > 0:
                                # Zobrazíme prvé hodnoty pre diagnostiku
                                sample_values = result_mfrr_da.loc[combined_mask_mfrr_da].dropna().head(3)
                                print(f"   📊 Prvé hodnoty: {list(sample_values)}")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR DA CBMP Up: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                            print(f"   🔍 Diagnostika:")
                            print(f"      - ReserveType='mFRR DA': {reservetype_count} riadkov")
                            print(f"      - TypeOfProduct='Standard': {typeofproduct_count} riadkov")
                            print(f"      - PriceType='CBMP': {pricetype_count} riadkov")
                        
                        result_df["(mFRR_DA)_CBMP_Up_Standard"] = result_mfrr_da
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(mFRR_DA)_CBMP_Up_Standard': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(mFRR_DA)_CBMP_Up_Standard'")
                        result_df["(mFRR_DA)_CBMP_Up_Standard"] = pd.NA
                    
                    ordered = result_df
                    columns_to_use = ["Čas", "AreaCode", "ResolutionCode", "aFRR+_up_Volume(MW)", "aFRR+_up_Price(MW/ISP)", "aFRR-_Down_Volume(MW)", "aFRR-_Down_Price(MW/ISP)", "mFRR+_Up_Volume(MW)", "mFRR+_Up_Price(MW/ISP)", "mFRR-_Down_Volume(MW)", "mFRR-_Down_Price(MW/ISP)", "(aFRR)_Average_Up_Standard", "(aFRR)_Average_Down_Standard", "(mFRR_SA)_CBMP_Up_Standard", "(mFRR_SA)_CBMP_Down_Standard", "(mFRR_DA)_CBMP_Up_Standard"]
                    
                    # Odstránime prázdne riadky PRED zoskupovaním - riadky kde je Čas prázdny
                    if "Čas" in ordered.columns:
                        before_filter = len(ordered)
                        # Odstránime riadky s prázdnym Časom
                        ordered = ordered[ordered["Čas"].notna()]
                        # Odstránime riadky kde je Čas prázdny string
                        ordered = ordered[ordered["Čas"].astype(str).str.strip() != ""]
                        # Odstránime riadky kde je Čas "nan" (ako string)
                        ordered = ordered[ordered["Čas"].astype(str).str.lower() != "nan"]
                        after_filter = len(ordered)
                        if after_filter < before_filter:
                            print(f"   🧹 Odstránené prázdne riadky (pred zoskupovaním): {before_filter} → {after_filter} riadkov")
                    
                    # Zoskupenie riadkov podľa času - ak majú rovnaký čas, zlúčime hodnoty
                    if "Čas" in ordered.columns and len(ordered) > 0:
                        print(f"   🔹 Zoskupujem riadky podľa času...")
                        before_count = len(ordered)
                        
                        # Vytvoríme dict pre agregáciu
                        agg_dict = {}
                        for col in ordered.columns:
                            if col == "Čas":
                                continue  # Čas je groupby kľúč
                            elif col == "aFRR+_up_Volume(MW)":
                                # Pre Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "aFRR+_up_Price(MW/ISP)":
                                # Pre Price použijeme first (prvá hodnota) - alebo môžeme použiť mean ak chceme priemer
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'  # Alebo 'mean' ak chceme priemer
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "aFRR-_Down_Volume(MW)":
                                # Pre Down Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "aFRR-_Down_Price(MW/ISP)":
                                # Pre Down Price použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "mFRR+_Up_Volume(MW)":
                                # Pre mFRR Up Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "mFRR+_Up_Price(MW/ISP)":
                                # Pre mFRR Up Price použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "mFRR-_Down_Volume(MW)":
                                # Pre mFRR Down Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "mFRR-_Down_Price(MW/ISP)":
                                # Pre mFRR Down Price použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(aFRR)_Average_Up_Standard":
                                # Pre Average Up použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(aFRR)_Average_Down_Standard":
                                # Pre Average Down použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(mFRR_SA)_CBMP_Up_Standard":
                                # Pre mFRR SA CBMP Up použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(mFRR_SA)_CBMP_Down_Standard":
                                # Pre mFRR SA CBMP Down použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(mFRR_DA)_CBMP_Up_Standard":
                                # Pre mFRR DA CBMP Up použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            else:
                                # Pre ostatné stĺpce (AreaCode, ResolutionCode) vezmeme prvú hodnotu
                                agg_dict[col] = 'first'
                        
                        # Zoskupíme podľa času
                        grouped = ordered.groupby("Čas", as_index=False, sort=False).agg(agg_dict)
                        
                        after_count = len(grouped)
                        print(f"   ✅ Zoskupené: {before_count} riadkov → {after_count} riadkov (podľa času)")
                        
                        # Odstránime prázdne riadky - riadky kde je Čas prázdny alebo kde sú všetky hodnoty prázdne
                        # Odstránime riadky s prázdnym Časom
                        if "Čas" in grouped.columns:
                            grouped = grouped[grouped["Čas"].notna()]
                            # Odstránime riadky kde je Čas prázdny string
                            grouped = grouped[grouped["Čas"].astype(str).str.strip() != ""]
                            # Odstránime riadky kde je Čas "nan" (ako string)
                            grouped = grouped[grouped["Čas"].astype(str).str.lower() != "nan"]
                        
                        # Odstránime riadky, kde sú všetky hodnoty okrem Času prázdne
                        # (ak máme len prázdne hodnoty v ostatných stĺpcoch)
                        other_cols = [col for col in grouped.columns if col != "Čas"]
                        if other_cols:
                            # Skontrolujeme, či má aspoň jeden stĺpec nejakú hodnotu
                            has_data = grouped[other_cols].notna().any(axis=1)
                            grouped = grouped[has_data]
                        
                        final_count = len(grouped)
                        if final_count < after_count:
                            print(f"   🧹 Odstránené prázdne riadky: {after_count} → {final_count} riadkov")
                        
                        ordered = grouped
                elif sheet_name == "DE_TransnetBW_PT15M":
                    # Špeciálna logika pre hárok DE_TransnetBW_PT15M - základné stĺpce + ďalšie stĺpce podľa potreby
                    print(f"   📋 Hárok {sheet_name}: vytváram základné stĺpce a ďalšie stĺpce")
                    
                    # Mapovanie stĺpcov
                    column_map = map_columns(df_sheet.columns)
                    renamed = df_sheet.rename(columns=column_map)
                    
                    # Vytvoríme nový DataFrame
                    result_df = pd.DataFrame(index=df_sheet.index)
                    
                    # 1. Stĺpec Čas - z ISP(UTC)
                    if "Čas" in renamed.columns:
                        result_df["Čas"] = renamed["Čas"]
                    else:
                        try:
                            isp_col = find_column(df_sheet, COLUMN_MAPPING["Čas"])
                            result_df["Čas"] = df_sheet[isp_col]
                        except ValueError:
                            print(f"   ⚠️ Stĺpec ISP(UTC) sa nenašiel, vytváram prázdny stĺpec Čas")
                            result_df["Čas"] = pd.NA
                    
                    # 2. Stĺpec AreaCode - už filtrované
                    if "AreaCode" in renamed.columns:
                        result_df["AreaCode"] = renamed["AreaCode"]
                    else:
                        try:
                            areacode_col = find_column(df_sheet, COLUMN_MAPPING["AreaCode"])
                            result_df["AreaCode"] = df_sheet[areacode_col]
                        except ValueError:
                            print(f"   ⚠️ Stĺpec AreaCode sa nenašiel, vytváram prázdny stĺpec AreaCode")
                            result_df["AreaCode"] = pd.NA
                    
                    # 3. Stĺpec ResolutionCode - konštantná hodnota "PT15M"
                    result_df["ResolutionCode"] = "PT15M"
                    
                    # 4. Stĺpec aFRR+_up_Volume(MW) - z Volume(MW) s filtrom
                    print(f"   🔹 Vypočítavam stĺpec 'aFRR+_up_Volume(MW)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        timehorizon_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
                        reservetype_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        direction_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        total_rows = len(df_sheet)
                        print(f"   📊 Celkový počet riadkov v df_sheet: {total_rows}")
                        
                        timehorizon_allowed = set(expand_allowed_values("TimeHorizon", ["Daily"]))
                        timehorizon_mask = df_sheet[timehorizon_col].astype(str).map(_normalize).isin(timehorizon_allowed)
                        timehorizon_count = timehorizon_mask.sum()
                        print(f"   📋 TimeHorizon='Daily': {timehorizon_count} riadkov ({timehorizon_count/total_rows*100:.1f}%)")
                        if timehorizon_count == 0:
                            unique_timehorizons = df_sheet[timehorizon_col].unique()[:10]
                            print(f"      ⚠️  Nájdené hodnoty TimeHorizon: {list(unique_timehorizons)}")
                        
                        reservetype_allowed = set(expand_allowed_values("ReserveType", ["aFRR"]))
                        reservetype_norm = df_sheet[reservetype_col].astype(str).map(_normalize)
                        reservetype_mask = reservetype_norm.isin(reservetype_allowed)
                        reservetype_mask |= reservetype_norm.str.contains("automatic frequency restoration reserve", case=False, na=False)
                        reservetype_count = reservetype_mask.sum()
                        print(f"   📋 ReserveType='aFRR': {reservetype_count} riadkov ({reservetype_count/total_rows*100:.1f}%)")
                        if reservetype_count == 0:
                            unique_reservetypes = df_sheet[reservetype_col].unique()[:10]
                            print(f"      ⚠️  Nájdené hodnoty ReserveType: {list(unique_reservetypes)}")
                        
                        typeofproduct_allowed = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask = df_sheet[typeofproduct_col].astype(str).map(_normalize).isin(typeofproduct_allowed)
                        typeofproduct_count = typeofproduct_mask.sum()
                        print(f"   📋 TypeOfProduct='Standard': {typeofproduct_count} riadkov ({typeofproduct_count/total_rows*100:.1f}%)")
                        if typeofproduct_count == 0:
                            unique_typeofproducts = df_sheet[typeofproduct_col].unique()[:10]
                            print(f"      ⚠️  Nájdené hodnoty TypeOfProduct: {list(unique_typeofproducts)}")
                        
                        direction_allowed = set(expand_allowed_values("Direction", ["Up"]))
                        direction_mask = df_sheet[direction_col].astype(str).map(_normalize).isin(direction_allowed)
                        direction_count = direction_mask.sum()
                        print(f"   📋 Direction='Up': {direction_count} riadkov ({direction_count/total_rows*100:.1f}%)")
                        if direction_count == 0:
                            unique_directions = df_sheet[direction_col].unique()[:10]
                            print(f"      ⚠️  Nájdené hodnoty Direction: {list(unique_directions)}")
                        
                        reservesource_allowed = set(expand_allowed_values("ReserveSource", ["Generation"]))
                        reservesource_mask = df_sheet[reservesource_col].astype(str).map(_normalize).isin(reservesource_allowed)
                        reservesource_count = reservesource_mask.sum()
                        print(f"   📋 ReserveSource='Generation': {reservesource_count} riadkov ({reservesource_count/total_rows*100:.1f}%)")
                        if reservesource_count == 0:
                            unique_reservesources = df_sheet[reservesource_col].unique()[:10]
                            print(f"      ⚠️  Nájdené hodnoty ReserveSource: {list(unique_reservesources)}")
                        
                        combined_mask = timehorizon_mask & reservetype_mask & typeofproduct_mask & direction_mask & reservesource_mask
                        combined_count = combined_mask.sum()
                        print(f"   📋 Kombinovaná maska (všetky podmienky): {combined_count} riadkov")
                        
                        result_volume = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask.any():
                            result_volume.loc[combined_mask] = df_sheet.loc[combined_mask, volume_col]
                            non_null_count = result_volume.loc[combined_mask].notna().sum()
                            print(f"   ✅ DOPLNENÉ Volume: {non_null_count} riadkov s hodnotami (z {combined_count} spĺňajúcich podmienky)")
                            if non_null_count < combined_count:
                                print(f"      ⚠️  {combined_count - non_null_count} riadkov má prázdnu hodnotu v Volume(MW)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                            print(f"   🔍 Diagnostika:")
                            print(f"      - TimeHorizon='Daily': {timehorizon_count} riadkov")
                            print(f"      - ReserveType='aFRR': {reservetype_count} riadkov")
                            print(f"      - TypeOfProduct='Standard': {typeofproduct_count} riadkov")
                            print(f"      - Direction='Up': {direction_count} riadkov")
                            print(f"      - ReserveSource='Generation': {reservesource_count} riadkov")
                        
                        result_df["aFRR+_up_Volume(MW)"] = result_volume
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'aFRR+_up_Volume(MW)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'aFRR+_up_Volume(MW)'")
                        result_df["aFRR+_up_Volume(MW)"] = pd.NA
                    
                    # 5. Stĺpec aFRR+_up_Price(MW/ISP) - z Price(MW/ISP) s rovnakými filtrami
                    print(f"   🔹 Vypočítavam stĺpec 'aFRR+_up_Price(MW/ISP)' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre Volume
                        price_col = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        
                        result_price = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask.any():
                            result_price.loc[combined_mask] = df_sheet.loc[combined_mask, price_col]
                            non_null_count = result_price.loc[combined_mask].notna().sum()
                            print(f"   ✅ DOPLNENÉ Price: {non_null_count} riadkov s hodnotami (z {combined_count} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["aFRR+_up_Price(MW/ISP)"] = result_price
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'aFRR+_up_Price(MW/ISP)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'aFRR+_up_Price(MW/ISP)'")
                        result_df["aFRR+_up_Price(MW/ISP)"] = pd.NA
                    
                    # 6. Stĺpec aFRR-_Down_Volume(MW) - z Volume(MW) s filtrom Direction = "Down"
                    print(f"   🔹 Vypočítavam stĺpec 'aFRR-_Down_Volume(MW)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce (použijeme rovnaké ako predtým, len zmeníme Direction)
                        timehorizon_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
                        reservetype_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        direction_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col_down = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky (Direction = "Down")
                        timehorizon_allowed_down = set(expand_allowed_values("TimeHorizon", ["Daily"]))
                        timehorizon_mask_down = df_sheet[timehorizon_col_down].astype(str).map(_normalize).isin(timehorizon_allowed_down)
                        
                        reservetype_allowed_down = set(expand_allowed_values("ReserveType", ["aFRR"]))
                        reservetype_norm_down = df_sheet[reservetype_col_down].astype(str).map(_normalize)
                        reservetype_mask_down = reservetype_norm_down.isin(reservetype_allowed_down)
                        reservetype_mask_down |= reservetype_norm_down.str.contains("automatic frequency restoration reserve", case=False, na=False)
                        
                        typeofproduct_allowed_down = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask_down = df_sheet[typeofproduct_col_down].astype(str).map(_normalize).isin(typeofproduct_allowed_down)
                        
                        direction_allowed_down = set(expand_allowed_values("Direction", ["Down"]))
                        direction_mask_down = df_sheet[direction_col_down].astype(str).map(_normalize).isin(direction_allowed_down)
                        
                        reservesource_allowed_down = set(expand_allowed_values("ReserveSource", ["Generation"]))
                        reservesource_mask_down = df_sheet[reservesource_col_down].astype(str).map(_normalize).isin(reservesource_allowed_down)
                        
                        combined_mask_down = timehorizon_mask_down & reservetype_mask_down & typeofproduct_mask_down & direction_mask_down & reservesource_mask_down
                        combined_count_down = combined_mask_down.sum()
                        
                        result_volume_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_down.any():
                            result_volume_down.loc[combined_mask_down] = df_sheet.loc[combined_mask_down, volume_col_down]
                            non_null_count = result_volume_down.loc[combined_mask_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ Down Volume: {non_null_count} riadkov s hodnotami (z {combined_count_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Down Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["aFRR-_Down_Volume(MW)"] = result_volume_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'aFRR-_Down_Volume(MW)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'aFRR-_Down_Volume(MW)'")
                        result_df["aFRR-_Down_Volume(MW)"] = pd.NA
                    
                    # 7. Stĺpec aFRR-_Down_Price(MW/ISP) - z Price(MW/ISP) s rovnakými filtrami ako Down Volume
                    print(f"   🔹 Vypočítavam stĺpec 'aFRR-_Down_Price(MW/ISP)' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre Down Volume
                        price_col_down = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        
                        result_price_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_down.any():
                            result_price_down.loc[combined_mask_down] = df_sheet.loc[combined_mask_down, price_col_down]
                            non_null_count = result_price_down.loc[combined_mask_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ Down Price: {non_null_count} riadkov s hodnotami (z {combined_count_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Down Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["aFRR-_Down_Price(MW/ISP)"] = result_price_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'aFRR-_Down_Price(MW/ISP)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'aFRR-_Down_Price(MW/ISP)'")
                        result_df["aFRR-_Down_Price(MW/ISP)"] = pd.NA
                    
                    # 8. Stĺpec mFRR+_up_Volume(MW) - z Volume(MW) s filtrami pre mFRR
                    print(f"   🔹 Vypočítavam stĺpec 'mFRR+_up_Volume(MW)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        timehorizon_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
                        reservetype_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        direction_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col_mfrr = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        timehorizon_allowed_mfrr = set(expand_allowed_values("TimeHorizon", ["Daily"]))
                        timehorizon_mask_mfrr = df_sheet[timehorizon_col_mfrr].astype(str).map(_normalize).isin(timehorizon_allowed_mfrr)
                        
                        reservetype_allowed_mfrr = set(expand_allowed_values("ReserveType", ["mFRR"]))
                        reservetype_norm_mfrr = df_sheet[reservetype_col_mfrr].astype(str).map(_normalize)
                        reservetype_mask_mfrr = reservetype_norm_mfrr.isin(reservetype_allowed_mfrr)
                        reservetype_mask_mfrr |= reservetype_norm_mfrr.str.contains("manual frequency restoration reserve", case=False, na=False)
                        
                        typeofproduct_allowed_mfrr = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask_mfrr = df_sheet[typeofproduct_col_mfrr].astype(str).map(_normalize).isin(typeofproduct_allowed_mfrr)
                        
                        direction_allowed_mfrr = set(expand_allowed_values("Direction", ["Up"]))
                        direction_mask_mfrr = df_sheet[direction_col_mfrr].astype(str).map(_normalize).isin(direction_allowed_mfrr)
                        
                        reservesource_allowed_mfrr = set(expand_allowed_values("ReserveSource", ["Generation"]))
                        reservesource_mask_mfrr = df_sheet[reservesource_col_mfrr].astype(str).map(_normalize).isin(reservesource_allowed_mfrr)
                        
                        combined_mask_mfrr = timehorizon_mask_mfrr & reservetype_mask_mfrr & typeofproduct_mask_mfrr & direction_mask_mfrr & reservesource_mask_mfrr
                        combined_count_mfrr = combined_mask_mfrr.sum()
                        
                        result_volume_mfrr = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr.any():
                            result_volume_mfrr.loc[combined_mask_mfrr] = df_sheet.loc[combined_mask_mfrr, volume_col_mfrr]
                            non_null_count = result_volume_mfrr.loc[combined_mask_mfrr].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR Up Volume: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR Up Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR+_up_Volume(MW)"] = result_volume_mfrr
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'mFRR+_up_Volume(MW)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'mFRR+_up_Volume(MW)'")
                        result_df["mFRR+_up_Volume(MW)"] = pd.NA
                    
                    # 9. Stĺpec mFRR+_up_Price(MW/ISP) - z Price(MW/ISP) s rovnakými filtrami ako mFRR Up Volume
                    print(f"   🔹 Vypočítavam stĺpec 'mFRR+_up_Price(MW/ISP)' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre mFRR Up Volume
                        price_col_mfrr = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        
                        result_price_mfrr = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr.any():
                            result_price_mfrr.loc[combined_mask_mfrr] = df_sheet.loc[combined_mask_mfrr, price_col_mfrr]
                            non_null_count = result_price_mfrr.loc[combined_mask_mfrr].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR Up Price: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR Up Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR+_up_Price(MW/ISP)"] = result_price_mfrr
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'mFRR+_up_Price(MW/ISP)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'mFRR+_up_Price(MW/ISP)'")
                        result_df["mFRR+_up_Price(MW/ISP)"] = pd.NA
                    
                    # 10. Stĺpec mFRR-_down_Volume(MW) - z Volume(MW) s filtrom Direction = "Down"
                    print(f"   🔹 Vypočítavam stĺpec 'mFRR-_down_Volume(MW)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce (použijeme rovnaké ako predtým, len zmeníme Direction na Down)
                        timehorizon_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
                        reservetype_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        direction_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col_mfrr_down = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky (Direction = "Down")
                        timehorizon_allowed_mfrr_down = set(expand_allowed_values("TimeHorizon", ["Daily"]))
                        timehorizon_mask_mfrr_down = df_sheet[timehorizon_col_mfrr_down].astype(str).map(_normalize).isin(timehorizon_allowed_mfrr_down)
                        
                        reservetype_allowed_mfrr_down = set(expand_allowed_values("ReserveType", ["mFRR"]))
                        reservetype_norm_mfrr_down = df_sheet[reservetype_col_mfrr_down].astype(str).map(_normalize)
                        reservetype_mask_mfrr_down = reservetype_norm_mfrr_down.isin(reservetype_allowed_mfrr_down)
                        reservetype_mask_mfrr_down |= reservetype_norm_mfrr_down.str.contains("manual frequency restoration reserve", case=False, na=False)
                        
                        typeofproduct_allowed_mfrr_down = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask_mfrr_down = df_sheet[typeofproduct_col_mfrr_down].astype(str).map(_normalize).isin(typeofproduct_allowed_mfrr_down)
                        
                        direction_allowed_mfrr_down = set(expand_allowed_values("Direction", ["Down"]))
                        direction_mask_mfrr_down = df_sheet[direction_col_mfrr_down].astype(str).map(_normalize).isin(direction_allowed_mfrr_down)
                        
                        reservesource_allowed_mfrr_down = set(expand_allowed_values("ReserveSource", ["Generation"]))
                        reservesource_mask_mfrr_down = df_sheet[reservesource_col_mfrr_down].astype(str).map(_normalize).isin(reservesource_allowed_mfrr_down)
                        
                        combined_mask_mfrr_down = timehorizon_mask_mfrr_down & reservetype_mask_mfrr_down & typeofproduct_mask_mfrr_down & direction_mask_mfrr_down & reservesource_mask_mfrr_down
                        combined_count_mfrr_down = combined_mask_mfrr_down.sum()
                        
                        result_volume_mfrr_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_down.any():
                            result_volume_mfrr_down.loc[combined_mask_mfrr_down] = df_sheet.loc[combined_mask_mfrr_down, volume_col_mfrr_down]
                            non_null_count = result_volume_mfrr_down.loc[combined_mask_mfrr_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR Down Volume: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR Down Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR-_down_Volume(MW)"] = result_volume_mfrr_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'mFRR-_down_Volume(MW)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'mFRR-_down_Volume(MW)'")
                        result_df["mFRR-_down_Volume(MW)"] = pd.NA
                    
                    # 11. Stĺpec mFRR-_down_Price(MW/ISP) - z Price(MW/ISP) s rovnakými filtrami ako mFRR Down Volume
                    print(f"   🔹 Vypočítavam stĺpec 'mFRR-_down_Price(MW/ISP)' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre mFRR Down Volume
                        price_col_mfrr_down = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        
                        result_price_mfrr_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_down.any():
                            result_price_mfrr_down.loc[combined_mask_mfrr_down] = df_sheet.loc[combined_mask_mfrr_down, price_col_mfrr_down]
                            non_null_count = result_price_mfrr_down.loc[combined_mask_mfrr_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR Down Price: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR Down Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR-_down_Price(MW/ISP)"] = result_price_mfrr_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'mFRR-_down_Price(MW/ISP)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'mFRR-_down_Price(MW/ISP)'")
                        result_df["mFRR-_down_Price(MW/ISP)"] = pd.NA
                    
                    # 12. Stĺpec (aFRR)_Average_Up_Standard - z NotSpecifiedUpPrice s filtrami
                    print(f"   🔹 Vypočítavam stĺpec '(aFRR)_Average_Up_Standard' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        reservetype_col_avg = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        pricetype_col_avg = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["PriceType"])
                        notspecifiedupprice_col = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedUpPrice"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        reservetype_allowed_avg = set(expand_allowed_values("ReserveType", ["aFRR"]))
                        reservetype_norm_avg = df_sheet[reservetype_col_avg].astype(str).map(_normalize)
                        reservetype_mask_avg = reservetype_norm_avg.isin(reservetype_allowed_avg)
                        reservetype_mask_avg |= reservetype_norm_avg.str.contains("automatic frequency restoration reserve", case=False, na=False)
                        
                        pricetype_allowed_avg = set(expand_allowed_values("PriceType", ["AVERAGE"]))
                        pricetype_mask_avg = df_sheet[pricetype_col_avg].astype(str).map(_normalize).isin(pricetype_allowed_avg)
                        
                        combined_mask_avg = reservetype_mask_avg & pricetype_mask_avg
                        combined_count_avg = combined_mask_avg.sum()
                        
                        result_avg_up = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_avg.any():
                            result_avg_up.loc[combined_mask_avg] = df_sheet.loc[combined_mask_avg, notspecifiedupprice_col]
                            non_null_count = result_avg_up.loc[combined_mask_avg].notna().sum()
                            print(f"   ✅ DOPLNENÉ (aFRR)_Average_Up_Standard: {non_null_count} riadkov s hodnotami (z {combined_count_avg} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ (aFRR)_Average_Up_Standard: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["(aFRR)_Average_Up_Standard"] = result_avg_up
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(aFRR)_Average_Up_Standard': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(aFRR)_Average_Up_Standard)'")
                        result_df["(aFRR)_Average_Up_Standard"] = pd.NA
                    
                    # 13. Stĺpec (aFRR)_Average_Down_Standard - z NotSpecifiedDownPrice s filtrami
                    print(f"   🔹 Vypočítavam stĺpec '(aFRR)_Average_Down_Standard' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnaké stĺpce ako pre Up, len zmeníme NotSpecifiedUpPrice na NotSpecifiedDownPrice
                        notspecifieddownprice_col = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedDownPrice"])
                        
                        # Použijeme rovnakú masku ako pre Up (reservetype_mask_avg & pricetype_mask_avg)
                        result_avg_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_avg.any():
                            result_avg_down.loc[combined_mask_avg] = df_sheet.loc[combined_mask_avg, notspecifieddownprice_col]
                            non_null_count = result_avg_down.loc[combined_mask_avg].notna().sum()
                            print(f"   ✅ DOPLNENÉ (aFRR)_Average_Down_Standard: {non_null_count} riadkov s hodnotami (z {combined_count_avg} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ (aFRR)_Average_Down_Standard: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["(aFRR)_Average_Down_Standard"] = result_avg_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(aFRR)_Average_Down_Standard': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(aFRR)_Average_Down_Standard)'")
                        result_df["(aFRR)_Average_Down_Standard"] = pd.NA
                    
                    # 14. Stĺpec (mFRR_SA)_CBMP_Up_Standard - z NotSpecifiedUpPrice s filtrami
                    print(f"   🔹 Vypočítavam stĺpec '(mFRR_SA)_CBMP_Up_Standard' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        reservetype_col_cbmp = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        pricetype_col_cbmp = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["PriceType"])
                        notspecifiedupprice_col_cbmp = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedUpPrice"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        reservetype_allowed_cbmp = set(expand_allowed_values("ReserveType", ["mFRR SA"]))
                        reservetype_norm_cbmp = df_sheet[reservetype_col_cbmp].astype(str).map(_normalize)
                        reservetype_mask_cbmp = reservetype_norm_cbmp.isin(reservetype_allowed_cbmp)
                        reservetype_mask_cbmp |= reservetype_norm_cbmp.str.contains("manual frequency restoration reserve scheduled activation", case=False, na=False)
                        
                        pricetype_allowed_cbmp = set(expand_allowed_values("PriceType", ["CBMP"]))
                        pricetype_mask_cbmp = df_sheet[pricetype_col_cbmp].astype(str).map(_normalize).isin(pricetype_allowed_cbmp)
                        
                        combined_mask_cbmp = reservetype_mask_cbmp & pricetype_mask_cbmp
                        combined_count_cbmp = combined_mask_cbmp.sum()
                        
                        result_cbmp_up = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_cbmp.any():
                            result_cbmp_up.loc[combined_mask_cbmp] = df_sheet.loc[combined_mask_cbmp, notspecifiedupprice_col_cbmp]
                            non_null_count = result_cbmp_up.loc[combined_mask_cbmp].notna().sum()
                            print(f"   ✅ DOPLNENÉ (mFRR_SA)_CBMP_Up_Standard: {non_null_count} riadkov s hodnotami (z {combined_count_cbmp} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ (mFRR_SA)_CBMP_Up_Standard: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["(mFRR_SA)_CBMP_Up_Standard"] = result_cbmp_up
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(mFRR_SA)_CBMP_Up_Standard': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(mFRR_SA)_CBMP_Up_Standard)'")
                        result_df["(mFRR_SA)_CBMP_Up_Standard"] = pd.NA
                    
                    # 15. Stĺpec (mFRR_SA)_CBMP_Down_Standard - z NotSpecifiedDownPrice s rovnakými filtrami ako CBMP Up
                    print(f"   🔹 Vypočítavam stĺpec '(mFRR_SA)_CBMP_Down_Standard' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre CBMP Up, len zmeníme NotSpecifiedUpPrice na NotSpecifiedDownPrice
                        notspecifieddownprice_col_cbmp = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedDownPrice"])
                        
                        result_cbmp_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_cbmp.any():
                            result_cbmp_down.loc[combined_mask_cbmp] = df_sheet.loc[combined_mask_cbmp, notspecifieddownprice_col_cbmp]
                            non_null_count = result_cbmp_down.loc[combined_mask_cbmp].notna().sum()
                            print(f"   ✅ DOPLNENÉ (mFRR_SA)_CBMP_Down_Standard: {non_null_count} riadkov s hodnotami (z {combined_count_cbmp} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ (mFRR_SA)_CBMP_Down_Standard: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["(mFRR_SA)_CBMP_Down_Standard"] = result_cbmp_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(mFRR_SA)_CBMP_Down_Standard': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(mFRR_SA)_CBMP_Down_Standard)'")
                        result_df["(mFRR_SA)_CBMP_Down_Standard"] = pd.NA
                    
                    # 16. Stĺpec (mFRR_DA)_CBMP_Up_Standard - z NotSpecifiedUpPrice s filtrami
                    print(f"   🔹 Vypočítavam stĺpec '(mFRR_DA)_CBMP_Up_Standard' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        reservetype_col_cbmp_da = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        pricetype_col_cbmp_da = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["PriceType"])
                        notspecifiedupprice_col_cbmp_da = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedUpPrice"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        reservetype_allowed_cbmp_da = set(expand_allowed_values("ReserveType", ["mFRR DA"]))
                        reservetype_norm_cbmp_da = df_sheet[reservetype_col_cbmp_da].astype(str).map(_normalize)
                        reservetype_mask_cbmp_da = reservetype_norm_cbmp_da.isin(reservetype_allowed_cbmp_da)
                        reservetype_mask_cbmp_da |= reservetype_norm_cbmp_da.str.contains("manual frequency restoration reserve direct activation", case=False, na=False)
                        
                        pricetype_allowed_cbmp_da = set(expand_allowed_values("PriceType", ["CBMP"]))
                        pricetype_mask_cbmp_da = df_sheet[pricetype_col_cbmp_da].astype(str).map(_normalize).isin(pricetype_allowed_cbmp_da)
                        
                        combined_mask_cbmp_da = reservetype_mask_cbmp_da & pricetype_mask_cbmp_da
                        combined_count_cbmp_da = combined_mask_cbmp_da.sum()
                        
                        result_cbmp_da_up = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_cbmp_da.any():
                            result_cbmp_da_up.loc[combined_mask_cbmp_da] = df_sheet.loc[combined_mask_cbmp_da, notspecifiedupprice_col_cbmp_da]
                            non_null_count = result_cbmp_da_up.loc[combined_mask_cbmp_da].notna().sum()
                            print(f"   ✅ DOPLNENÉ (mFRR_DA)_CBMP_Up_Standard: {non_null_count} riadkov s hodnotami (z {combined_count_cbmp_da} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ (mFRR_DA)_CBMP_Up_Standard: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["(mFRR_DA)_CBMP_Up_Standard"] = result_cbmp_da_up
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(mFRR_DA)_CBMP_Up_Standard': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(mFRR_DA)_CBMP_Up_Standard)'")
                        result_df["(mFRR_DA)_CBMP_Up_Standard"] = pd.NA
                    
                    ordered = result_df
                    # Použijú sa všetky stĺpce z result_df - môžeš pridávať ďalšie stĺpce bez obmedzení
                    
                    # Odstránime prázdne riadky PRED zoskupovaním - riadky kde je Čas prázdny
                    if "Čas" in ordered.columns:
                        before_filter = len(ordered)
                        ordered = ordered[ordered["Čas"].notna()]
                        ordered = ordered[ordered["Čas"].astype(str).str.strip() != ""]
                        ordered = ordered[ordered["Čas"].astype(str).str.lower() != "nan"]
                        after_filter = len(ordered)
                        if after_filter < before_filter:
                            print(f"   🧹 Odstránené prázdne riadky (pred zoskupovaním): {before_filter} → {after_filter} riadkov")
                    
                    # Zoskupenie riadkov podľa času - ak majú rovnaký čas, zlúčime hodnoty
                    if "Čas" in ordered.columns and len(ordered) > 0:
                        print(f"   🔹 Zoskupujem riadky podľa času...")
                        before_count = len(ordered)
                        
                        # Vytvoríme dict pre agregáciu
                        agg_dict = {}
                        for col in ordered.columns:
                            if col == "Čas":
                                continue  # Čas je groupby kľúč
                            elif col == "aFRR+_up_Volume(MW)":
                                # Pre Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "aFRR+_up_Price(MW/ISP)":
                                # Pre Price použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "aFRR-_Down_Volume(MW)":
                                # Pre Down Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "aFRR-_Down_Price(MW/ISP)":
                                # Pre Down Price použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "mFRR+_up_Volume(MW)":
                                # Pre mFRR Up Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "mFRR+_up_Price(MW/ISP)":
                                # Pre mFRR Up Price použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "mFRR-_down_Volume(MW)":
                                # Pre mFRR Down Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "mFRR-_down_Price(MW/ISP)":
                                # Pre mFRR Down Price použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(aFRR)_Average_Up_Standard":
                                # Pre (aFRR)_Average_Up_Standard použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(aFRR)_Average_Down_Standard":
                                # Pre (aFRR)_Average_Down_Standard použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(mFRR_SA)_CBMP_Up_Standard":
                                # Pre (mFRR_SA)_CBMP_Up_Standard použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(mFRR_SA)_CBMP_Down_Standard":
                                # Pre (mFRR_SA)_CBMP_Down_Standard použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(mFRR_DA)_CBMP_Up_Standard":
                                # Pre (mFRR_DA)_CBMP_Up_Standard použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            else:
                                # Pre všetky ostatné stĺpce vezmeme prvú hodnotu
                                agg_dict[col] = 'first'
                        
                        # Zoskupíme podľa času
                        grouped = ordered.groupby("Čas", as_index=False, sort=False).agg(agg_dict)
                        
                        after_count = len(grouped)
                        print(f"   ✅ Zoskupené: {before_count} riadkov → {after_count} riadkov (podľa času)")
                        
                        # Odstránime prázdne riadky
                        if "Čas" in grouped.columns:
                            grouped = grouped[grouped["Čas"].notna()]
                            grouped = grouped[grouped["Čas"].astype(str).str.strip() != ""]
                            grouped = grouped[grouped["Čas"].astype(str).str.lower() != "nan"]
                        
                        final_count = len(grouped)
                        if final_count < after_count:
                            print(f"   🧹 Odstránené prázdne riadky: {after_count} → {final_count} riadkov")
                        
                        ordered = grouped
                elif sheet_name == "HR_PT15M":
                    # Špeciálna logika pre hárok HR_PT15M - základné stĺpce
                    print(f"   📋 Hárok {sheet_name}: vytváram základné stĺpce")
                    
                    # Mapovanie stĺpcov
                    column_map = map_columns(df_sheet.columns)
                    renamed = df_sheet.rename(columns=column_map)
                    
                    # Vytvoríme nový DataFrame
                    result_df = pd.DataFrame(index=df_sheet.index)
                    
                    # 1. Stĺpec Čas - z ISP(UTC)
                    if "Čas" in renamed.columns:
                        result_df["Čas"] = renamed["Čas"]
                    else:
                        try:
                            isp_col = find_column(df_sheet, COLUMN_MAPPING["Čas"])
                            result_df["Čas"] = df_sheet[isp_col]
                        except ValueError:
                            print(f"   ⚠️ Stĺpec ISP(UTC) sa nenašiel, vytváram prázdny stĺpec Čas")
                            result_df["Čas"] = pd.NA
                    
                    # 2. Stĺpec AreaCode - už filtrované (ak je filter)
                    if "AreaCode" in renamed.columns:
                        result_df["AreaCode"] = renamed["AreaCode"]
                    else:
                        try:
                            areacode_col = find_column(df_sheet, COLUMN_MAPPING["AreaCode"])
                            result_df["AreaCode"] = df_sheet[areacode_col]
                        except ValueError:
                            print(f"   ⚠️ Stĺpec AreaCode sa nenašiel, vytváram prázdny stĺpec AreaCode")
                            result_df["AreaCode"] = pd.NA
                    
                    # 3. Stĺpec ResolutionCode - konštantná hodnota "PT15M"
                    result_df["ResolutionCode"] = "PT15M"
                    
                    # 4. Stĺpec aFRR+_up_Volume(MW) - z Volume(MW) s filtrami
                    print(f"   🔹 Vypočítavam stĺpec 'aFRR+_up_Volume(MW)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        reservetype_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        direction_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        reservetype_allowed = set(expand_allowed_values("ReserveType", ["aFRR"]))
                        reservetype_norm = df_sheet[reservetype_col].astype(str).map(_normalize)
                        reservetype_mask = reservetype_norm.isin(reservetype_allowed)
                        reservetype_mask |= reservetype_norm.str.contains("automatic frequency restoration reserve", case=False, na=False)
                        
                        typeofproduct_allowed = set(expand_allowed_values("TypeOfProduct", ["Local"]))
                        typeofproduct_mask = df_sheet[typeofproduct_col].astype(str).map(_normalize).isin(typeofproduct_allowed)
                        
                        direction_allowed = set(expand_allowed_values("Direction", ["Up"]))
                        direction_mask = df_sheet[direction_col].astype(str).map(_normalize).isin(direction_allowed)
                        
                        reservesource_allowed = set(expand_allowed_values("ReserveSource", ["Generation", "Mixed"]))
                        reservesource_mask = df_sheet[reservesource_col].astype(str).map(_normalize).isin(reservesource_allowed)
                        reservesource_count = reservesource_mask.sum()
                        print(f"   📋 ReserveSource='Generation' alebo 'Mixed': {reservesource_count} riadkov (z {len(df_sheet)} celkovo)")
                        if reservesource_count == 0:
                            unique_reservesources = df_sheet[reservesource_col].astype(str).unique()[:10]
                            print(f"   ⚠️  V dátach sú tieto hodnoty ReserveSource: {list(unique_reservesources)}")
                            print(f"   🔍 Hľadané hodnoty (normalizované): {reservesource_allowed}")
                        
                        reservetype_count = reservetype_mask.sum()
                        typeofproduct_count = typeofproduct_mask.sum()
                        direction_count = direction_mask.sum()
                        print(f"   📋 ReserveType='aFRR': {reservetype_count} riadkov")
                        print(f"   📋 TypeOfProduct='Local': {typeofproduct_count} riadkov")
                        print(f"   📋 Direction='Up': {direction_count} riadkov")
                        
                        combined_mask = reservetype_mask & typeofproduct_mask & direction_mask & reservesource_mask
                        combined_count = combined_mask.sum()
                        
                        result_volume = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask.any():
                            result_volume.loc[combined_mask] = df_sheet.loc[combined_mask, volume_col]
                            non_null_count = result_volume.loc[combined_mask].notna().sum()
                            print(f"   ✅ DOPLNENÉ aFRR+ Up Volume: {non_null_count} riadkov s hodnotami (z {combined_count} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ aFRR+ Up Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                            print(f"   🔍 Diagnostika: ReserveType={reservetype_count}, TypeOfProduct={typeofproduct_count}, Direction={direction_count}, ReserveSource={reservesource_count}")
                        
                        result_df["aFRR+_up_Volume(MW)"] = result_volume
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'aFRR+_up_Volume(MW)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'aFRR+_up_Volume(MW)'")
                        result_df["aFRR+_up_Volume(MW)"] = pd.NA
                    
                    # 5. Stĺpec aFRR+_up_Price(MW/ISP) - z Price(MW/ISP) s rovnakými filtrami ako aFRR+ Up Volume
                    print(f"   🔹 Vypočítavam stĺpec 'aFRR+_up_Price(MW/ISP)' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre aFRR+ Up Volume
                        price_col = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        
                        result_price = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask.any():
                            result_price.loc[combined_mask] = df_sheet.loc[combined_mask, price_col]
                            non_null_count = result_price.loc[combined_mask].notna().sum()
                            print(f"   ✅ DOPLNENÉ aFRR+ Up Price: {non_null_count} riadkov s hodnotami (z {combined_count} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ aFRR+ Up Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["aFRR+_up_Price(MW/ISP)"] = result_price
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'aFRR+_up_Price(MW/ISP)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'aFRR+_up_Price(MW/ISP)'")
                        result_df["aFRR+_up_Price(MW/ISP)"] = pd.NA
                    
                    # 6. Stĺpec aFRR-_Down_Volume(MW) - z Volume(MW) s filtrami
                    print(f"   🔹 Vypočítavam stĺpec 'aFRR-_Down_Volume(MW)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        reservetype_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        direction_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col_down = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        reservetype_allowed_down = set(expand_allowed_values("ReserveType", ["aFRR"]))
                        reservetype_norm_down = df_sheet[reservetype_col_down].astype(str).map(_normalize)
                        reservetype_mask_down = reservetype_norm_down.isin(reservetype_allowed_down)
                        reservetype_mask_down |= reservetype_norm_down.str.contains("automatic frequency restoration reserve", case=False, na=False)
                        
                        typeofproduct_allowed_down = set(expand_allowed_values("TypeOfProduct", ["Local"]))
                        typeofproduct_mask_down = df_sheet[typeofproduct_col_down].astype(str).map(_normalize).isin(typeofproduct_allowed_down)
                        
                        direction_allowed_down = set(expand_allowed_values("Direction", ["Down"]))
                        direction_mask_down = df_sheet[direction_col_down].astype(str).map(_normalize).isin(direction_allowed_down)
                        
                        reservesource_allowed_down = set(expand_allowed_values("ReserveSource", ["Generation", "Mixed"]))
                        reservesource_mask_down = df_sheet[reservesource_col_down].astype(str).map(_normalize).isin(reservesource_allowed_down)
                        reservesource_count_down = reservesource_mask_down.sum()
                        print(f"   📋 ReserveSource='Generation' alebo 'Mixed': {reservesource_count_down} riadkov (z {len(df_sheet)} celkovo)")
                        if reservesource_count_down == 0:
                            unique_reservesources_down = df_sheet[reservesource_col_down].astype(str).unique()[:10]
                            print(f"   ⚠️  V dátach sú tieto hodnoty ReserveSource: {list(unique_reservesources_down)}")
                            print(f"   🔍 Hľadané hodnoty (normalizované): {reservesource_allowed_down}")
                        
                        reservetype_count_down = reservetype_mask_down.sum()
                        typeofproduct_count_down = typeofproduct_mask_down.sum()
                        direction_count_down = direction_mask_down.sum()
                        print(f"   📋 ReserveType='aFRR': {reservetype_count_down} riadkov")
                        print(f"   📋 TypeOfProduct='Local': {typeofproduct_count_down} riadkov")
                        print(f"   📋 Direction='Down': {direction_count_down} riadkov")
                        
                        combined_mask_down = reservetype_mask_down & typeofproduct_mask_down & direction_mask_down & reservesource_mask_down
                        combined_count_down = combined_mask_down.sum()
                        
                        result_volume_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_down.any():
                            result_volume_down.loc[combined_mask_down] = df_sheet.loc[combined_mask_down, volume_col_down]
                            non_null_count = result_volume_down.loc[combined_mask_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ aFRR- Down Volume: {non_null_count} riadkov s hodnotami (z {combined_count_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ aFRR- Down Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                            print(f"   🔍 Diagnostika: ReserveType={reservetype_count_down}, TypeOfProduct={typeofproduct_count_down}, Direction={direction_count_down}, ReserveSource={reservesource_count_down}")
                        
                        result_df["aFRR-_Down_Volume(MW)"] = result_volume_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'aFRR-_Down_Volume(MW)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'aFRR-_Down_Volume(MW)'")
                        result_df["aFRR-_Down_Volume(MW)"] = pd.NA
                    
                    # 7. Stĺpec aFRR-_Down_Price(MW/ISP) - z Price(MW/ISP) s rovnakými filtrami ako aFRR- Down Volume
                    print(f"   🔹 Vypočítavam stĺpec 'aFRR-_Down_Price(MW/ISP)' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre aFRR- Down Volume
                        price_col_down = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        
                        result_price_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_down.any():
                            result_price_down.loc[combined_mask_down] = df_sheet.loc[combined_mask_down, price_col_down]
                            non_null_count = result_price_down.loc[combined_mask_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ aFRR- Down Price: {non_null_count} riadkov s hodnotami (z {combined_count_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ aFRR- Down Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["aFRR-_Down_Price(MW/ISP)"] = result_price_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'aFRR-_Down_Price(MW/ISP)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'aFRR-_Down_Price(MW/ISP)'")
                        result_df["aFRR-_Down_Price(MW/ISP)"] = pd.NA
                    
                    # 8. Stĺpec mFRR+_up_Volume(MW) - z Volume(MW) s filtrami
                    print(f"   🔹 Vypočítavam stĺpec 'mFRR+_up_Volume(MW)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        reservetype_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        direction_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col_mfrr = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        reservetype_allowed_mfrr = set(expand_allowed_values("ReserveType", ["mFRR"]))
                        reservetype_norm_mfrr = df_sheet[reservetype_col_mfrr].astype(str).map(_normalize)
                        reservetype_mask_mfrr = reservetype_norm_mfrr.isin(reservetype_allowed_mfrr)
                        reservetype_mask_mfrr |= reservetype_norm_mfrr.str.contains("manual frequency restoration reserve", case=False, na=False)
                        
                        typeofproduct_allowed_mfrr = set(expand_allowed_values("TypeOfProduct", ["Local"]))
                        typeofproduct_mask_mfrr = df_sheet[typeofproduct_col_mfrr].astype(str).map(_normalize).isin(typeofproduct_allowed_mfrr)
                        
                        direction_allowed_mfrr = set(expand_allowed_values("Direction", ["Up"]))
                        direction_mask_mfrr = df_sheet[direction_col_mfrr].astype(str).map(_normalize).isin(direction_allowed_mfrr)
                        
                        reservesource_allowed_mfrr = set(expand_allowed_values("ReserveSource", ["Mixed"]))
                        reservesource_mask_mfrr = df_sheet[reservesource_col_mfrr].astype(str).map(_normalize).isin(reservesource_allowed_mfrr)
                        
                        combined_mask_mfrr = reservetype_mask_mfrr & typeofproduct_mask_mfrr & direction_mask_mfrr & reservesource_mask_mfrr
                        combined_count_mfrr = combined_mask_mfrr.sum()
                        
                        result_volume_mfrr = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr.any():
                            result_volume_mfrr.loc[combined_mask_mfrr] = df_sheet.loc[combined_mask_mfrr, volume_col_mfrr]
                            non_null_count = result_volume_mfrr.loc[combined_mask_mfrr].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR+ Up Volume: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR+ Up Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR+_up_Volume(MW)"] = result_volume_mfrr
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'mFRR+_up_Volume(MW)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'mFRR+_up_Volume(MW)'")
                        result_df["mFRR+_up_Volume(MW)"] = pd.NA
                    
                    # 9. Stĺpec mFRR+_up_Price(MW/ISP) - z Price(MW/ISP) s rovnakými filtrami ako mFRR+ Up Volume
                    print(f"   🔹 Vypočítavam stĺpec 'mFRR+_up_Price(MW/ISP)' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre mFRR+ Up Volume
                        price_col_mfrr = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        
                        result_price_mfrr = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr.any():
                            result_price_mfrr.loc[combined_mask_mfrr] = df_sheet.loc[combined_mask_mfrr, price_col_mfrr]
                            non_null_count = result_price_mfrr.loc[combined_mask_mfrr].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR+ Up Price: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR+ Up Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR+_up_Price(MW/ISP)"] = result_price_mfrr
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'mFRR+_up_Price(MW/ISP)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'mFRR+_up_Price(MW/ISP)'")
                        result_df["mFRR+_up_Price(MW/ISP)"] = pd.NA
                    
                    # 10. Stĺpec mFRR-_Down_Volume(MW) - z Volume(MW) s filtrami
                    print(f"   🔹 Vypočítavam stĺpec 'mFRR-_Down_Volume(MW)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        reservetype_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        direction_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col_mfrr_down = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        reservetype_allowed_mfrr_down = set(expand_allowed_values("ReserveType", ["mFRR"]))
                        reservetype_norm_mfrr_down = df_sheet[reservetype_col_mfrr_down].astype(str).map(_normalize)
                        reservetype_mask_mfrr_down = reservetype_norm_mfrr_down.isin(reservetype_allowed_mfrr_down)
                        reservetype_mask_mfrr_down |= reservetype_norm_mfrr_down.str.contains("manual frequency restoration reserve", case=False, na=False)
                        
                        typeofproduct_allowed_mfrr_down = set(expand_allowed_values("TypeOfProduct", ["Local"]))
                        typeofproduct_mask_mfrr_down = df_sheet[typeofproduct_col_mfrr_down].astype(str).map(_normalize).isin(typeofproduct_allowed_mfrr_down)
                        
                        direction_allowed_mfrr_down = set(expand_allowed_values("Direction", ["Down"]))
                        direction_mask_mfrr_down = df_sheet[direction_col_mfrr_down].astype(str).map(_normalize).isin(direction_allowed_mfrr_down)
                        
                        reservesource_allowed_mfrr_down = set(expand_allowed_values("ReserveSource", ["Mixed"]))
                        reservesource_mask_mfrr_down = df_sheet[reservesource_col_mfrr_down].astype(str).map(_normalize).isin(reservesource_allowed_mfrr_down)
                        
                        combined_mask_mfrr_down = reservetype_mask_mfrr_down & typeofproduct_mask_mfrr_down & direction_mask_mfrr_down & reservesource_mask_mfrr_down
                        combined_count_mfrr_down = combined_mask_mfrr_down.sum()
                        
                        result_volume_mfrr_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_down.any():
                            result_volume_mfrr_down.loc[combined_mask_mfrr_down] = df_sheet.loc[combined_mask_mfrr_down, volume_col_mfrr_down]
                            non_null_count = result_volume_mfrr_down.loc[combined_mask_mfrr_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR- Down Volume: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR- Down Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR-_Down_Volume(MW)"] = result_volume_mfrr_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'mFRR-_Down_Volume(MW)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'mFRR-_Down_Volume(MW)'")
                        result_df["mFRR-_Down_Volume(MW)"] = pd.NA
                    
                    # 11. Stĺpec mFRR-_Down_Price(MW/ISP) - z Price(MW/ISP) s rovnakými filtrami ako mFRR- Down Volume
                    print(f"   🔹 Vypočítavam stĺpec 'mFRR-_Down_Price(MW/ISP)' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre mFRR- Down Volume
                        price_col_mfrr_down = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        
                        result_price_mfrr_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_down.any():
                            result_price_mfrr_down.loc[combined_mask_mfrr_down] = df_sheet.loc[combined_mask_mfrr_down, price_col_mfrr_down]
                            non_null_count = result_price_mfrr_down.loc[combined_mask_mfrr_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR- Down Price: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR- Down Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR-_Down_Price(MW/ISP)"] = result_price_mfrr_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'mFRR-_Down_Price(MW/ISP)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'mFRR-_Down_Price(MW/ISP)'")
                        result_df["mFRR-_Down_Price(MW/ISP)"] = pd.NA
                    
                    # 12. Stĺpec (aFRR)_Average_Up_Standard_Generation - z GenerationUpPrice s filtrami
                    print(f"   🔹 Vypočítavam stĺpec '(aFRR)_Average_Up_Standard_Generation' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        reservetype_col_avg_gen = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_avg_gen = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        pricetype_col_avg_gen = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["PriceType"])
                        generationupprice_col_avg_gen = find_column(df_sheet, COLUMN_MAPPING["GenerationUpPrice"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        reservetype_allowed_avg_gen = set(expand_allowed_values("ReserveType", ["aFRR"]))
                        reservetype_norm_avg_gen = df_sheet[reservetype_col_avg_gen].astype(str).map(_normalize)
                        reservetype_mask_avg_gen = reservetype_norm_avg_gen.isin(reservetype_allowed_avg_gen)
                        reservetype_mask_avg_gen |= reservetype_norm_avg_gen.str.contains("automatic frequency restoration reserve", case=False, na=False)
                        
                        typeofproduct_allowed_avg_gen = set(expand_allowed_values("TypeOfProduct", ["NotSpecified"]))
                        typeofproduct_mask_avg_gen = df_sheet[typeofproduct_col_avg_gen].astype(str).map(_normalize).isin(typeofproduct_allowed_avg_gen)
                        
                        pricetype_allowed_avg_gen = set(expand_allowed_values("PriceType", ["AVERAGE"]))
                        pricetype_mask_avg_gen = df_sheet[pricetype_col_avg_gen].astype(str).map(_normalize).isin(pricetype_allowed_avg_gen)
                        
                        reservetype_count_avg_gen = reservetype_mask_avg_gen.sum()
                        typeofproduct_count_avg_gen = typeofproduct_mask_avg_gen.sum()
                        pricetype_count_avg_gen = pricetype_mask_avg_gen.sum()
                        print(f"   📋 ReserveType='aFRR': {reservetype_count_avg_gen} riadkov")
                        print(f"   📋 TypeOfProduct='NotSpecified': {typeofproduct_count_avg_gen} riadkov")
                        print(f"   📋 PriceType='AVERAGE': {pricetype_count_avg_gen} riadkov")
                        
                        combined_mask_avg_gen = reservetype_mask_avg_gen & typeofproduct_mask_avg_gen & pricetype_mask_avg_gen
                        combined_count_avg_gen = combined_mask_avg_gen.sum()
                        
                        result_avg_gen_up = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_avg_gen.any():
                            result_avg_gen_up.loc[combined_mask_avg_gen] = df_sheet.loc[combined_mask_avg_gen, generationupprice_col_avg_gen]
                            non_null_count = result_avg_gen_up.loc[combined_mask_avg_gen].notna().sum()
                            print(f"   ✅ DOPLNENÉ (aFRR)_Average_Up_Standard_Generation: {non_null_count} riadkov s hodnotami (z {combined_count_avg_gen} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ (aFRR)_Average_Up_Standard_Generation: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                            print(f"   🔍 Diagnostika: ReserveType={reservetype_count_avg_gen}, TypeOfProduct={typeofproduct_count_avg_gen}, PriceType={pricetype_count_avg_gen}")
                        
                        result_df["(aFRR)_Average_Up_Standard_Generation"] = result_avg_gen_up
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(aFRR)_Average_Up_Standard_Generation': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(aFRR)_Average_Up_Standard_Generation)'")
                        result_df["(aFRR)_Average_Up_Standard_Generation"] = pd.NA
                    
                    # 13. Stĺpec (aFRR)_Average_Down_Standard_Generation - z GenerationDownPrice s rovnakými filtrami ako Average Up
                    print(f"   🔹 Vypočítavam stĺpec '(aFRR)_Average_Down_Standard_Generation' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre Average Up
                        generationdownprice_col_avg_gen = find_column(df_sheet, COLUMN_MAPPING["GenerationDownPrice"])
                        
                        result_avg_gen_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_avg_gen.any():
                            result_avg_gen_down.loc[combined_mask_avg_gen] = df_sheet.loc[combined_mask_avg_gen, generationdownprice_col_avg_gen]
                            non_null_count = result_avg_gen_down.loc[combined_mask_avg_gen].notna().sum()
                            print(f"   ✅ DOPLNENÉ (aFRR)_Average_Down_Standard_Generation: {non_null_count} riadkov s hodnotami (z {combined_count_avg_gen} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ (aFRR)_Average_Down_Standard_Generation: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["(aFRR)_Average_Down_Standard_Generation"] = result_avg_gen_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(aFRR)_Average_Down_Standard_Generation': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(aFRR)_Average_Down_Standard_Generation)'")
                        result_df["(aFRR)_Average_Down_Standard_Generation"] = pd.NA
                    
                    # 14. Stĺpec (mFRR)_Average_Up - z GenerationUpPrice s filtrami
                    print(f"   🔹 Vypočítavam stĺpec '(mFRR)_Average_Up' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        reservetype_col_mfrr_avg = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_mfrr_avg = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        pricetype_col_mfrr_avg = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["PriceType"])
                        notspecifiedupprice_col_mfrr_avg = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedUpPrice"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        reservetype_allowed_mfrr_avg = set(expand_allowed_values("ReserveType", ["mFRR"]))
                        reservetype_norm_mfrr_avg = df_sheet[reservetype_col_mfrr_avg].astype(str).map(_normalize)
                        reservetype_mask_mfrr_avg = reservetype_norm_mfrr_avg.isin(reservetype_allowed_mfrr_avg)
                        reservetype_mask_mfrr_avg |= reservetype_norm_mfrr_avg.str.contains("manual frequency restoration reserve", case=False, na=False)
                        
                        typeofproduct_allowed_mfrr_avg = set(expand_allowed_values("TypeOfProduct", ["NotSpecified"]))
                        typeofproduct_mask_mfrr_avg = df_sheet[typeofproduct_col_mfrr_avg].astype(str).map(_normalize).isin(typeofproduct_allowed_mfrr_avg)
                        
                        pricetype_allowed_mfrr_avg = set(expand_allowed_values("PriceType", ["AVERAGE"]))
                        pricetype_mask_mfrr_avg = df_sheet[pricetype_col_mfrr_avg].astype(str).map(_normalize).isin(pricetype_allowed_mfrr_avg)
                        
                        reservetype_count_mfrr_avg = reservetype_mask_mfrr_avg.sum()
                        typeofproduct_count_mfrr_avg = typeofproduct_mask_mfrr_avg.sum()
                        pricetype_count_mfrr_avg = pricetype_mask_mfrr_avg.sum()
                        print(f"   📋 ReserveType='mFRR': {reservetype_count_mfrr_avg} riadkov")
                        print(f"   📋 TypeOfProduct='NotSpecified': {typeofproduct_count_mfrr_avg} riadkov")
                        print(f"   📋 PriceType='AVERAGE': {pricetype_count_mfrr_avg} riadkov")
                        
                        combined_mask_mfrr_avg = reservetype_mask_mfrr_avg & typeofproduct_mask_mfrr_avg & pricetype_mask_mfrr_avg
                        combined_count_mfrr_avg = combined_mask_mfrr_avg.sum()
                        
                        result_mfrr_avg_up = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_avg.any():
                            result_mfrr_avg_up.loc[combined_mask_mfrr_avg] = df_sheet.loc[combined_mask_mfrr_avg, notspecifiedupprice_col_mfrr_avg]
                            non_null_count = result_mfrr_avg_up.loc[combined_mask_mfrr_avg].notna().sum()
                            print(f"   ✅ DOPLNENÉ (mFRR)_Average_Up: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_avg} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ (mFRR)_Average_Up: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                            print(f"   🔍 Diagnostika: ReserveType={reservetype_count_mfrr_avg}, TypeOfProduct={typeofproduct_count_mfrr_avg}, PriceType={pricetype_count_mfrr_avg}")
                        
                        result_df["(mFRR)_Average_Up"] = result_mfrr_avg_up
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(mFRR)_Average_Up': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(mFRR)_Average_Up)'")
                        result_df["(mFRR)_Average_Up"] = pd.NA
                    
                    # 15. Stĺpec (mFRR)_Average_Down - z NotSpecifiedDownPrice s rovnakými filtrami ako mFRR Average Up
                    print(f"   🔹 Vypočítavam stĺpec '(mFRR)_Average_Down' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre mFRR Average Up
                        notspecifieddownprice_col_mfrr_avg = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedDownPrice"])
                        
                        result_mfrr_avg_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_avg.any():
                            result_mfrr_avg_down.loc[combined_mask_mfrr_avg] = df_sheet.loc[combined_mask_mfrr_avg, notspecifieddownprice_col_mfrr_avg]
                            non_null_count = result_mfrr_avg_down.loc[combined_mask_mfrr_avg].notna().sum()
                            print(f"   ✅ DOPLNENÉ (mFRR)_Average_Down: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_avg} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ (mFRR)_Average_Down: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["(mFRR)_Average_Down"] = result_mfrr_avg_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(mFRR)_Average_Down': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(mFRR)_Average_Down)'")
                        result_df["(mFRR)_Average_Down"] = pd.NA
                    
                    ordered = result_df
                    # Použijú sa všetky stĺpce z result_df - môžeš pridávať ďalšie stĺpce bez obmedzení
                    
                    # Odstránime prázdne riadky PRED zoskupovaním - riadky kde je Čas prázdny
                    if "Čas" in ordered.columns:
                        before_filter = len(ordered)
                        # Odstránime riadky s prázdnym Časom
                        ordered = ordered[ordered["Čas"].notna()]
                        # Odstránime riadky kde je Čas prázdny string
                        ordered = ordered[ordered["Čas"].astype(str).str.strip() != ""]
                        # Odstránime riadky kde je Čas "nan" (ako string)
                        ordered = ordered[ordered["Čas"].astype(str).str.lower() != "nan"]
                        
                        after_filter = len(ordered)
                        if after_filter < before_filter:
                            print(f"   🧹 Odstránené prázdne riadky: {before_filter} → {after_filter} riadkov")
                    
                    # Zoskupíme podľa času (ak existujú duplikáty)
                    if "Čas" in ordered.columns and len(ordered) > 0:
                        before_count = len(ordered)
                        agg_dict = {}
                        for col in ordered.columns:
                            if col == "Čas":
                                continue
                            elif col == "ResolutionCode":
                                # Pre ResolutionCode vezmeme prvú hodnotu
                                agg_dict[col] = 'first'
                            elif col == "AreaCode":
                                # Pre AreaCode vezmeme prvú hodnotu
                                agg_dict[col] = 'first'
                            elif col == "aFRR+_up_Volume(MW)":
                                # Pre Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "aFRR+_up_Price(MW/ISP)":
                                # Pre Price použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "aFRR-_Down_Volume(MW)":
                                # Pre Down Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "aFRR-_Down_Price(MW/ISP)":
                                # Pre Down Price použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "mFRR+_up_Volume(MW)":
                                # Pre mFRR Up Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "mFRR+_up_Price(MW/ISP)":
                                # Pre mFRR Up Price použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "mFRR-_Down_Volume(MW)":
                                # Pre mFRR Down Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "mFRR-_Down_Price(MW/ISP)":
                                # Pre mFRR Down Price použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(aFRR)_Average_Up_Standard_Generation":
                                # Pre (aFRR)_Average_Up_Standard_Generation použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(aFRR)_Average_Down_Standard_Generation":
                                # Pre (aFRR)_Average_Down_Standard_Generation použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(mFRR)_Average_Up":
                                # Pre (mFRR)_Average_Up použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(mFRR)_Average_Down":
                                # Pre (mFRR)_Average_Down použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            else:
                                # Pre všetky ostatné stĺpce vezmeme prvú hodnotu
                                agg_dict[col] = 'first'
                        
                        # Zoskupíme podľa času
                        grouped = ordered.groupby("Čas", as_index=False, sort=False).agg(agg_dict)
                        
                        after_count = len(grouped)
                        print(f"   ✅ Zoskupené: {before_count} riadkov → {after_count} riadkov (podľa času)")
                        
                        # Odstránime prázdne riadky PO zoskupovaní
                        if "Čas" in grouped.columns:
                            grouped = grouped[grouped["Čas"].notna()]
                            grouped = grouped[grouped["Čas"].astype(str).str.strip() != ""]
                            grouped = grouped[grouped["Čas"].astype(str).str.lower() != "nan"]
                        
                        final_count = len(grouped)
                        if final_count < after_count:
                            print(f"   🧹 Odstránené prázdne riadky: {after_count} → {final_count} riadkov")
                        
                        ordered = grouped
                elif sheet_name == "AT_PT15M":
                    # Špeciálna logika pre hárok AT_PT15M - základné stĺpce
                    print(f"   📋 Hárok {sheet_name}: vytváram základné stĺpce")
                    
                    # Mapovanie stĺpcov
                    column_map = map_columns(df_sheet.columns)
                    renamed = df_sheet.rename(columns=column_map)
                    
                    # Vytvoríme nový DataFrame
                    result_df = pd.DataFrame(index=df_sheet.index)
                    
                    # 1. Stĺpec Čas - z ISP(UTC)
                    if "Čas" in renamed.columns:
                        result_df["Čas"] = renamed["Čas"]
                    else:
                        try:
                            isp_col = find_column(df_sheet, COLUMN_MAPPING["Čas"])
                            result_df["Čas"] = df_sheet[isp_col]
                        except ValueError:
                            print(f"   ⚠️ Stĺpec ISP(UTC) sa nenašiel, vytváram prázdny stĺpec Čas")
                            result_df["Čas"] = pd.NA
                    
                    # 2. Stĺpec AreaCode - už filtrované (ak je filter)
                    if "AreaCode" in renamed.columns:
                        result_df["AreaCode"] = renamed["AreaCode"]
                    else:
                        try:
                            areacode_col = find_column(df_sheet, COLUMN_MAPPING["AreaCode"])
                            result_df["AreaCode"] = df_sheet[areacode_col]
                        except ValueError:
                            print(f"   ⚠️ Stĺpec AreaCode sa nenašiel, vytváram prázdny stĺpec AreaCode")
                            result_df["AreaCode"] = pd.NA
                    
                    # 3. Stĺpec ResolutionCode - konštantná hodnota "PT15M"
                    result_df["ResolutionCode"] = "PT15M"
                    
                    # 4. Stĺpec aFRR+_up_Volume(MW) - z Volume(MW) s filtrom
                    print(f"   🔹 Vypočítavam stĺpec 'aFRR+_up_Volume(MW)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        timehorizon_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
                        reservetype_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        direction_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        timehorizon_allowed = set(expand_allowed_values("TimeHorizon", ["Daily"]))
                        timehorizon_mask = df_sheet[timehorizon_col].astype(str).map(_normalize).isin(timehorizon_allowed)
                        
                        reservetype_allowed = set(expand_allowed_values("ReserveType", ["aFRR"]))
                        reservetype_norm = df_sheet[reservetype_col].astype(str).map(_normalize)
                        reservetype_mask = reservetype_norm.isin(reservetype_allowed)
                        reservetype_mask |= reservetype_norm.str.contains("automatic frequency restoration reserve", case=False, na=False)
                        
                        typeofproduct_allowed = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask = df_sheet[typeofproduct_col].astype(str).map(_normalize).isin(typeofproduct_allowed)
                        
                        direction_allowed = set(expand_allowed_values("Direction", ["Up"]))
                        direction_mask = df_sheet[direction_col].astype(str).map(_normalize).isin(direction_allowed)
                        
                        reservesource_allowed = set(expand_allowed_values("ReserveSource", ["Generation"]))
                        reservesource_mask = df_sheet[reservesource_col].astype(str).map(_normalize).isin(reservesource_allowed)
                        
                        combined_mask = timehorizon_mask & reservetype_mask & typeofproduct_mask & direction_mask & reservesource_mask
                        combined_count = combined_mask.sum()
                        
                        result_volume = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask.any():
                            result_volume.loc[combined_mask] = df_sheet.loc[combined_mask, volume_col]
                            non_null_count = result_volume.loc[combined_mask].notna().sum()
                            print(f"   ✅ DOPLNENÉ Volume: {non_null_count} riadkov s hodnotami (z {combined_count} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["aFRR+_up_Volume(MW)"] = result_volume
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'aFRR+_up_Volume(MW)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'aFRR+_up_Volume(MW)'")
                        result_df["aFRR+_up_Volume(MW)"] = pd.NA
                    
                    # 5. Stĺpec aFRR+_up_Price(MW/ISP) - z Price(MW/ISP) s rovnakými filtrami
                    print(f"   🔹 Vypočítavam stĺpec 'aFRR+_up_Price(MW/ISP)' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre Volume
                        price_col = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        
                        result_price = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask.any():
                            result_price.loc[combined_mask] = df_sheet.loc[combined_mask, price_col]
                            non_null_count = result_price.loc[combined_mask].notna().sum()
                            print(f"   ✅ DOPLNENÉ Price: {non_null_count} riadkov s hodnotami (z {combined_count} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["aFRR+_up_Price(MW/ISP)"] = result_price
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'aFRR+_up_Price(MW/ISP)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'aFRR+_up_Price(MW/ISP)'")
                        result_df["aFRR+_up_Price(MW/ISP)"] = pd.NA
                    
                    # 6. Stĺpec aFRR-_Down_Volume(MW) - z Volume(MW) s filtrom Direction = "Down"
                    print(f"   🔹 Vypočítavam stĺpec 'aFRR-_Down_Volume(MW)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce (použijeme rovnaké ako predtým, len zmeníme Direction)
                        timehorizon_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
                        reservetype_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        direction_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col_down = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky (Direction = "Down")
                        timehorizon_allowed_down = set(expand_allowed_values("TimeHorizon", ["Daily"]))
                        timehorizon_mask_down = df_sheet[timehorizon_col_down].astype(str).map(_normalize).isin(timehorizon_allowed_down)
                        
                        reservetype_allowed_down = set(expand_allowed_values("ReserveType", ["aFRR"]))
                        reservetype_norm_down = df_sheet[reservetype_col_down].astype(str).map(_normalize)
                        reservetype_mask_down = reservetype_norm_down.isin(reservetype_allowed_down)
                        reservetype_mask_down |= reservetype_norm_down.str.contains("automatic frequency restoration reserve", case=False, na=False)
                        
                        typeofproduct_allowed_down = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask_down = df_sheet[typeofproduct_col_down].astype(str).map(_normalize).isin(typeofproduct_allowed_down)
                        
                        direction_allowed_down = set(expand_allowed_values("Direction", ["Down"]))
                        direction_mask_down = df_sheet[direction_col_down].astype(str).map(_normalize).isin(direction_allowed_down)
                        
                        reservesource_allowed_down = set(expand_allowed_values("ReserveSource", ["Generation"]))
                        reservesource_mask_down = df_sheet[reservesource_col_down].astype(str).map(_normalize).isin(reservesource_allowed_down)
                        
                        combined_mask_down = timehorizon_mask_down & reservetype_mask_down & typeofproduct_mask_down & direction_mask_down & reservesource_mask_down
                        combined_count_down = combined_mask_down.sum()
                        
                        result_volume_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_down.any():
                            result_volume_down.loc[combined_mask_down] = df_sheet.loc[combined_mask_down, volume_col_down]
                            non_null_count = result_volume_down.loc[combined_mask_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ Down Volume: {non_null_count} riadkov s hodnotami (z {combined_count_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Down Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["aFRR-_Down_Volume(MW)"] = result_volume_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'aFRR-_Down_Volume(MW)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'aFRR-_Down_Volume(MW)'")
                        result_df["aFRR-_Down_Volume(MW)"] = pd.NA
                    
                    # 7. Stĺpec aFRR-_down_Price(MW/ISP) - z Price(MW/ISP) s rovnakými filtrami ako Down Volume
                    print(f"   🔹 Vypočítavam stĺpec 'aFRR-_down_Price(MW/ISP)' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre Down Volume
                        price_col_down = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        
                        result_price_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_down.any():
                            result_price_down.loc[combined_mask_down] = df_sheet.loc[combined_mask_down, price_col_down]
                            non_null_count = result_price_down.loc[combined_mask_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ Down Price: {non_null_count} riadkov s hodnotami (z {combined_count_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Down Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["aFRR-_down_Price(MW/ISP)"] = result_price_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'aFRR-_down_Price(MW/ISP)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'aFRR-_down_Price(MW/ISP)'")
                        result_df["aFRR-_down_Price(MW/ISP)"] = pd.NA
                    
                    # 8. Stĺpec mFRR+_up_Volume(MW) - z Volume(MW) s filtrami pre mFRR
                    print(f"   🔹 Vypočítavam stĺpec 'mFRR+_up_Volume(MW)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        timehorizon_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
                        reservetype_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        direction_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col_mfrr = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        timehorizon_allowed_mfrr = set(expand_allowed_values("TimeHorizon", ["Daily"]))
                        timehorizon_mask_mfrr = df_sheet[timehorizon_col_mfrr].astype(str).map(_normalize).isin(timehorizon_allowed_mfrr)
                        
                        reservetype_allowed_mfrr = set(expand_allowed_values("ReserveType", ["mFRR"]))
                        reservetype_norm_mfrr = df_sheet[reservetype_col_mfrr].astype(str).map(_normalize)
                        reservetype_mask_mfrr = reservetype_norm_mfrr.isin(reservetype_allowed_mfrr)
                        reservetype_mask_mfrr |= reservetype_norm_mfrr.str.contains("manual frequency restoration reserve", case=False, na=False)
                        
                        typeofproduct_allowed_mfrr = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask_mfrr = df_sheet[typeofproduct_col_mfrr].astype(str).map(_normalize).isin(typeofproduct_allowed_mfrr)
                        
                        direction_allowed_mfrr = set(expand_allowed_values("Direction", ["Up"]))
                        direction_mask_mfrr = df_sheet[direction_col_mfrr].astype(str).map(_normalize).isin(direction_allowed_mfrr)
                        
                        reservesource_allowed_mfrr = set(expand_allowed_values("ReserveSource", ["Generation"]))
                        reservesource_mask_mfrr = df_sheet[reservesource_col_mfrr].astype(str).map(_normalize).isin(reservesource_allowed_mfrr)
                        
                        combined_mask_mfrr = timehorizon_mask_mfrr & reservetype_mask_mfrr & typeofproduct_mask_mfrr & direction_mask_mfrr & reservesource_mask_mfrr
                        combined_count_mfrr = combined_mask_mfrr.sum()
                        
                        result_volume_mfrr = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr.any():
                            result_volume_mfrr.loc[combined_mask_mfrr] = df_sheet.loc[combined_mask_mfrr, volume_col_mfrr]
                            non_null_count = result_volume_mfrr.loc[combined_mask_mfrr].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR Up Volume: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR Up Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR+_up_Volume(MW)"] = result_volume_mfrr
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'mFRR+_up_Volume(MW)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'mFRR+_up_Volume(MW)'")
                        result_df["mFRR+_up_Volume(MW)"] = pd.NA
                    
                    # 9. Stĺpec mFRR+_up_Price(MW/ISP) - z Price(MW/ISP) s rovnakými filtrami ako mFRR Up Volume
                    print(f"   🔹 Vypočítavam stĺpec 'mFRR+_up_Price(MW/ISP)' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre mFRR Up Volume
                        price_col_mfrr = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        
                        result_price_mfrr = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr.any():
                            result_price_mfrr.loc[combined_mask_mfrr] = df_sheet.loc[combined_mask_mfrr, price_col_mfrr]
                            non_null_count = result_price_mfrr.loc[combined_mask_mfrr].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR Up Price: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR Up Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR+_up_Price(MW/ISP)"] = result_price_mfrr
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'mFRR+_up_Price(MW/ISP)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'mFRR+_up_Price(MW/ISP)'")
                        result_df["mFRR+_up_Price(MW/ISP)"] = pd.NA
                    
                    # 10. Stĺpec mFRR-_down_Volume(MW) - z Volume(MW) s filtrom Direction = "Down"
                    print(f"   🔹 Vypočítavam stĺpec 'mFRR-_down_Volume(MW)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce (použijeme rovnaké ako predtým, len zmeníme Direction na Down)
                        timehorizon_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
                        reservetype_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        direction_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col_mfrr_down = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky (Direction = "Down")
                        timehorizon_allowed_mfrr_down = set(expand_allowed_values("TimeHorizon", ["Daily"]))
                        timehorizon_mask_mfrr_down = df_sheet[timehorizon_col_mfrr_down].astype(str).map(_normalize).isin(timehorizon_allowed_mfrr_down)
                        
                        reservetype_allowed_mfrr_down = set(expand_allowed_values("ReserveType", ["mFRR"]))
                        reservetype_norm_mfrr_down = df_sheet[reservetype_col_mfrr_down].astype(str).map(_normalize)
                        reservetype_mask_mfrr_down = reservetype_norm_mfrr_down.isin(reservetype_allowed_mfrr_down)
                        reservetype_mask_mfrr_down |= reservetype_norm_mfrr_down.str.contains("manual frequency restoration reserve", case=False, na=False)
                        
                        typeofproduct_allowed_mfrr_down = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask_mfrr_down = df_sheet[typeofproduct_col_mfrr_down].astype(str).map(_normalize).isin(typeofproduct_allowed_mfrr_down)
                        
                        direction_allowed_mfrr_down = set(expand_allowed_values("Direction", ["Down"]))
                        direction_mask_mfrr_down = df_sheet[direction_col_mfrr_down].astype(str).map(_normalize).isin(direction_allowed_mfrr_down)
                        
                        reservesource_allowed_mfrr_down = set(expand_allowed_values("ReserveSource", ["Generation"]))
                        reservesource_mask_mfrr_down = df_sheet[reservesource_col_mfrr_down].astype(str).map(_normalize).isin(reservesource_allowed_mfrr_down)
                        
                        combined_mask_mfrr_down = timehorizon_mask_mfrr_down & reservetype_mask_mfrr_down & typeofproduct_mask_mfrr_down & direction_mask_mfrr_down & reservesource_mask_mfrr_down
                        combined_count_mfrr_down = combined_mask_mfrr_down.sum()
                        
                        result_volume_mfrr_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_down.any():
                            result_volume_mfrr_down.loc[combined_mask_mfrr_down] = df_sheet.loc[combined_mask_mfrr_down, volume_col_mfrr_down]
                            non_null_count = result_volume_mfrr_down.loc[combined_mask_mfrr_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR Down Volume: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR Down Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR-_down_Volume(MW)"] = result_volume_mfrr_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'mFRR-_down_Volume(MW)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'mFRR-_down_Volume(MW)'")
                        result_df["mFRR-_down_Volume(MW)"] = pd.NA
                    
                    # 11. Stĺpec mFRR-_down_Price(MW/ISP) - z Price(MW/ISP) s rovnakými filtrami ako mFRR Down Volume
                    print(f"   🔹 Vypočítavam stĺpec 'mFRR-_down_Price(MW/ISP)' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre mFRR Down Volume
                        price_col_mfrr_down = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        
                        result_price_mfrr_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_down.any():
                            result_price_mfrr_down.loc[combined_mask_mfrr_down] = df_sheet.loc[combined_mask_mfrr_down, price_col_mfrr_down]
                            non_null_count = result_price_mfrr_down.loc[combined_mask_mfrr_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR Down Price: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR Down Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR-_down_Price(MW/ISP)"] = result_price_mfrr_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'mFRR-_down_Price(MW/ISP)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'mFRR-_down_Price(MW/ISP)'")
                        result_df["mFRR-_down_Price(MW/ISP)"] = pd.NA
                    
                    # 12. Stĺpec (aFRR)_Marginal_Up_Standard - z GenerationUpPrice s filtrami
                    print(f"   🔹 Vypočítavam stĺpec '(aFRR)_Marginal_Up_Standard' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        reservetype_col_marginal = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_marginal = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        pricetype_col_marginal = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["PriceType"])
                        generationupprice_col = find_column(df_sheet, COLUMN_MAPPING["GenerationUpPrice"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        reservetype_allowed_marginal = set(expand_allowed_values("ReserveType", ["aFRR"]))
                        reservetype_norm_marginal = df_sheet[reservetype_col_marginal].astype(str).map(_normalize)
                        reservetype_mask_marginal = reservetype_norm_marginal.isin(reservetype_allowed_marginal)
                        reservetype_mask_marginal |= reservetype_norm_marginal.str.contains("automatic frequency restoration reserve", case=False, na=False)
                        
                        typeofproduct_allowed_marginal = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask_marginal = df_sheet[typeofproduct_col_marginal].astype(str).map(_normalize).isin(typeofproduct_allowed_marginal)
                        
                        pricetype_allowed_marginal = set(expand_allowed_values("PriceType", ["MARGINAL"]))
                        pricetype_mask_marginal = df_sheet[pricetype_col_marginal].astype(str).map(_normalize).isin(pricetype_allowed_marginal)
                        
                        combined_mask_marginal = reservetype_mask_marginal & typeofproduct_mask_marginal & pricetype_mask_marginal
                        combined_count_marginal = combined_mask_marginal.sum()
                        
                        result_marginal_up = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_marginal.any():
                            result_marginal_up.loc[combined_mask_marginal] = df_sheet.loc[combined_mask_marginal, generationupprice_col]
                            non_null_count = result_marginal_up.loc[combined_mask_marginal].notna().sum()
                            print(f"   ✅ DOPLNENÉ (aFRR)_Marginal_Up_Standard: {non_null_count} riadkov s hodnotami (z {combined_count_marginal} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ (aFRR)_Marginal_Up_Standard: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["(aFRR)_Marginal_Up_Standard"] = result_marginal_up
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(aFRR)_Marginal_Up_Standard': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(aFRR)_Marginal_Up_Standard)'")
                        result_df["(aFRR)_Marginal_Up_Standard"] = pd.NA
                    
                    # 13. Stĺpec (aFRR)_Marginal_Down_Standard - z GenerationDownPrice s filtrami
                    print(f"   🔹 Vypočítavam stĺpec '(aFRR)_Marginal_Down_Standard' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        reservetype_col_marginal_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_marginal_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        pricetype_col_marginal_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["PriceType"])
                        generationdownprice_col = find_column(df_sheet, COLUMN_MAPPING["GenerationDownPrice"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        reservetype_allowed_marginal_down = set(expand_allowed_values("ReserveType", ["aFRR"]))
                        reservetype_norm_marginal_down = df_sheet[reservetype_col_marginal_down].astype(str).map(_normalize)
                        reservetype_mask_marginal_down = reservetype_norm_marginal_down.isin(reservetype_allowed_marginal_down)
                        reservetype_mask_marginal_down |= reservetype_norm_marginal_down.str.contains("automatic frequency restoration reserve", case=False, na=False)
                        
                        typeofproduct_allowed_marginal_down = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask_marginal_down = df_sheet[typeofproduct_col_marginal_down].astype(str).map(_normalize).isin(typeofproduct_allowed_marginal_down)
                        
                        pricetype_allowed_marginal_down = set(expand_allowed_values("PriceType", ["MARGINAL"]))
                        pricetype_mask_marginal_down = df_sheet[pricetype_col_marginal_down].astype(str).map(_normalize).isin(pricetype_allowed_marginal_down)
                        
                        combined_mask_marginal_down = reservetype_mask_marginal_down & typeofproduct_mask_marginal_down & pricetype_mask_marginal_down
                        combined_count_marginal_down = combined_mask_marginal_down.sum()
                        
                        result_marginal_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_marginal_down.any():
                            result_marginal_down.loc[combined_mask_marginal_down] = df_sheet.loc[combined_mask_marginal_down, generationdownprice_col]
                            non_null_count = result_marginal_down.loc[combined_mask_marginal_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ (aFRR)_Marginal_Down_Standard: {non_null_count} riadkov s hodnotami (z {combined_count_marginal_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ (aFRR)_Marginal_Down_Standard: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["(aFRR)_Marginal_Down_Standard"] = result_marginal_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(aFRR)_Marginal_Down_Standard': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(aFRR)_Marginal_Down_Standard)'")
                        result_df["(aFRR)_Marginal_Down_Standard"] = pd.NA
                    
                    # 14. Stĺpec (mFRR_SA)_CBMP_Up_Standard - z NotSpecifiedUpPrice s filtrami
                    print(f"   🔹 Vypočítavam stĺpec '(mFRR_SA)_CBMP_Up_Standard' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        reservetype_col_mfrr_sa = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_mfrr_sa = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        pricetype_col_mfrr_sa = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["PriceType"])
                        notspecifiedupprice_col_mfrr_sa = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedUpPrice"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        reservetype_allowed_mfrr_sa = set(expand_allowed_values("ReserveType", ["mFRR SA"]))
                        reservetype_norm_mfrr_sa = df_sheet[reservetype_col_mfrr_sa].astype(str).map(_normalize)
                        reservetype_mask_mfrr_sa = reservetype_norm_mfrr_sa.isin(reservetype_allowed_mfrr_sa)
                        reservetype_mask_mfrr_sa |= reservetype_norm_mfrr_sa.str.contains("manual frequency restoration reserve scheduled activation", case=False, na=False)
                        
                        typeofproduct_allowed_mfrr_sa = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask_mfrr_sa = df_sheet[typeofproduct_col_mfrr_sa].astype(str).map(_normalize).isin(typeofproduct_allowed_mfrr_sa)
                        
                        pricetype_allowed_mfrr_sa = set(expand_allowed_values("PriceType", ["CBMP"]))
                        pricetype_mask_mfrr_sa = df_sheet[pricetype_col_mfrr_sa].astype(str).map(_normalize).isin(pricetype_allowed_mfrr_sa)
                        
                        combined_mask_mfrr_sa = reservetype_mask_mfrr_sa & typeofproduct_mask_mfrr_sa & pricetype_mask_mfrr_sa
                        combined_count_mfrr_sa = combined_mask_mfrr_sa.sum()
                        
                        result_mfrr_sa_up = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_sa.any():
                            result_mfrr_sa_up.loc[combined_mask_mfrr_sa] = df_sheet.loc[combined_mask_mfrr_sa, notspecifiedupprice_col_mfrr_sa]
                            non_null_count = result_mfrr_sa_up.loc[combined_mask_mfrr_sa].notna().sum()
                            print(f"   ✅ DOPLNENÉ (mFRR_SA)_CBMP_Up_Standard: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_sa} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ (mFRR_SA)_CBMP_Up_Standard: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["(mFRR_SA)_CBMP_Up_Standard"] = result_mfrr_sa_up
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(mFRR_SA)_CBMP_Up_Standard': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(mFRR_SA)_CBMP_Up_Standard)'")
                        result_df["(mFRR_SA)_CBMP_Up_Standard"] = pd.NA
                    
                    # 15. Stĺpec (mFRR_SA)_CBMP_Down_Standard - z NotSpecifiedDownPrice s rovnakými filtrami ako mFRR_SA Up
                    print(f"   🔹 Vypočítavam stĺpec '(mFRR_SA)_CBMP_Down_Standard' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre mFRR_SA Up
                        notspecifieddownprice_col_mfrr_sa = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedDownPrice"])
                        
                        result_mfrr_sa_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_sa.any():
                            result_mfrr_sa_down.loc[combined_mask_mfrr_sa] = df_sheet.loc[combined_mask_mfrr_sa, notspecifieddownprice_col_mfrr_sa]
                            non_null_count = result_mfrr_sa_down.loc[combined_mask_mfrr_sa].notna().sum()
                            print(f"   ✅ DOPLNENÉ (mFRR_SA)_CBMP_Down_Standard: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_sa} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ (mFRR_SA)_CBMP_Down_Standard: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["(mFRR_SA)_CBMP_Down_Standard"] = result_mfrr_sa_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(mFRR_SA)_CBMP_Down_Standard': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(mFRR_SA)_CBMP_Down_Standard)'")
                        result_df["(mFRR_SA)_CBMP_Down_Standard"] = pd.NA
                    
                    # 16. Stĺpec (mFRR_DA)_CBMP_Up_Standard - z NotSpecifiedUpPrice s filtrami
                    print(f"   🔹 Vypočítavam stĺpec '(mFRR_DA)_CBMP_Up_Standard' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        reservetype_col_mfrr_da = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_mfrr_da = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        pricetype_col_mfrr_da = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["PriceType"])
                        notspecifiedupprice_col_mfrr_da = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedUpPrice"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        reservetype_allowed_mfrr_da = set(expand_allowed_values("ReserveType", ["mFRR DA"]))
                        reservetype_norm_mfrr_da = df_sheet[reservetype_col_mfrr_da].astype(str).map(_normalize)
                        reservetype_mask_mfrr_da = reservetype_norm_mfrr_da.isin(reservetype_allowed_mfrr_da)
                        reservetype_mask_mfrr_da |= reservetype_norm_mfrr_da.str.contains("manual frequency restoration reserve direct activation", case=False, na=False)
                        
                        typeofproduct_allowed_mfrr_da = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask_mfrr_da = df_sheet[typeofproduct_col_mfrr_da].astype(str).map(_normalize).isin(typeofproduct_allowed_mfrr_da)
                        
                        pricetype_allowed_mfrr_da = set(expand_allowed_values("PriceType", ["CBMP"]))
                        pricetype_mask_mfrr_da = df_sheet[pricetype_col_mfrr_da].astype(str).map(_normalize).isin(pricetype_allowed_mfrr_da)
                        
                        combined_mask_mfrr_da = reservetype_mask_mfrr_da & typeofproduct_mask_mfrr_da & pricetype_mask_mfrr_da
                        combined_count_mfrr_da = combined_mask_mfrr_da.sum()
                        
                        result_mfrr_da_up = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_da.any():
                            result_mfrr_da_up.loc[combined_mask_mfrr_da] = df_sheet.loc[combined_mask_mfrr_da, notspecifiedupprice_col_mfrr_da]
                            non_null_count = result_mfrr_da_up.loc[combined_mask_mfrr_da].notna().sum()
                            print(f"   ✅ DOPLNENÉ (mFRR_DA)_CBMP_Up_Standard: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_da} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ (mFRR_DA)_CBMP_Up_Standard: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["(mFRR_DA)_CBMP_Up_Standard"] = result_mfrr_da_up
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(mFRR_DA)_CBMP_Up_Standard': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(mFRR_DA)_CBMP_Up_Standard)'")
                        result_df["(mFRR_DA)_CBMP_Up_Standard"] = pd.NA
                    
                    # 17. Stĺpec (mFRR)_CBMP_Gen_Up_Standard - z GenerationUpPrice s filtrami
                    print(f"   🔹 Vypočítavam stĺpec '(mFRR)_CBMP_Gen_Up_Standard' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        reservetype_col_mfrr_gen = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_mfrr_gen = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        pricetype_col_mfrr_gen = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["PriceType"])
                        generationupprice_col_mfrr_gen = find_column(df_sheet, COLUMN_MAPPING["GenerationUpPrice"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        reservetype_allowed_mfrr_gen = set(expand_allowed_values("ReserveType", ["mFRR"]))
                        reservetype_norm_mfrr_gen = df_sheet[reservetype_col_mfrr_gen].astype(str).map(_normalize)
                        reservetype_mask_mfrr_gen = reservetype_norm_mfrr_gen.isin(reservetype_allowed_mfrr_gen)
                        reservetype_mask_mfrr_gen |= reservetype_norm_mfrr_gen.str.contains("manual frequency restoration reserve", case=False, na=False)
                        
                        typeofproduct_allowed_mfrr_gen = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask_mfrr_gen = df_sheet[typeofproduct_col_mfrr_gen].astype(str).map(_normalize).isin(typeofproduct_allowed_mfrr_gen)
                        
                        pricetype_allowed_mfrr_gen = set(expand_allowed_values("PriceType", ["CBMP"]))
                        pricetype_mask_mfrr_gen = df_sheet[pricetype_col_mfrr_gen].astype(str).map(_normalize).isin(pricetype_allowed_mfrr_gen)
                        
                        combined_mask_mfrr_gen = reservetype_mask_mfrr_gen & typeofproduct_mask_mfrr_gen & pricetype_mask_mfrr_gen
                        combined_count_mfrr_gen = combined_mask_mfrr_gen.sum()
                        
                        result_mfrr_gen_up = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_gen.any():
                            result_mfrr_gen_up.loc[combined_mask_mfrr_gen] = df_sheet.loc[combined_mask_mfrr_gen, generationupprice_col_mfrr_gen]
                            non_null_count = result_mfrr_gen_up.loc[combined_mask_mfrr_gen].notna().sum()
                            print(f"   ✅ DOPLNENÉ (mFRR)_CBMP_Gen_Up_Standard: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_gen} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ (mFRR)_CBMP_Gen_Up_Standard: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["(mFRR)_CBMP_Gen_Up_Standard"] = result_mfrr_gen_up
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(mFRR)_CBMP_Gen_Up_Standard': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(mFRR)_CBMP_Gen_Up_Standard)'")
                        result_df["(mFRR)_CBMP_Gen_Up_Standard"] = pd.NA
                    
                    # 18. Stĺpec (mFRR)_CBMP_Gen_Down_Standard - z GenerationDownPrice s rovnakými filtrami ako mFRR Gen Up
                    print(f"   🔹 Vypočítavam stĺpec '(mFRR)_CBMP_Gen_Down_Standard' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre mFRR Gen Up
                        generationdownprice_col_mfrr_gen = find_column(df_sheet, COLUMN_MAPPING["GenerationDownPrice"])
                        
                        result_mfrr_gen_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_gen.any():
                            result_mfrr_gen_down.loc[combined_mask_mfrr_gen] = df_sheet.loc[combined_mask_mfrr_gen, generationdownprice_col_mfrr_gen]
                            non_null_count = result_mfrr_gen_down.loc[combined_mask_mfrr_gen].notna().sum()
                            print(f"   ✅ DOPLNENÉ (mFRR)_CBMP_Gen_Down_Standard: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_gen} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ (mFRR)_CBMP_Gen_Down_Standard: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["(mFRR)_CBMP_Gen_Down_Standard"] = result_mfrr_gen_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(mFRR)_CBMP_Gen_Down_Standard': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(mFRR)_CBMP_Gen_Down_Standard)'")
                        result_df["(mFRR)_CBMP_Gen_Down_Standard"] = pd.NA
                    
                    ordered = result_df
                    # Použijú sa všetky stĺpce z result_df - môžeš pridávať ďalšie stĺpce bez obmedzení
                    
                    # Odstránime prázdne riadky PRED zoskupovaním - riadky kde je Čas prázdny
                    if "Čas" in ordered.columns:
                        before_filter = len(ordered)
                        ordered = ordered[ordered["Čas"].notna()]
                        ordered = ordered[ordered["Čas"].astype(str).str.strip() != ""]
                        ordered = ordered[ordered["Čas"].astype(str).str.lower() != "nan"]
                        after_filter = len(ordered)
                        if after_filter < before_filter:
                            print(f"   🧹 Odstránené prázdne riadky (pred zoskupovaním): {before_filter} → {after_filter} riadkov")
                    
                    # Zoskupenie riadkov podľa času - ak majú rovnaký čas, zlúčime hodnoty
                    if "Čas" in ordered.columns and len(ordered) > 0:
                        print(f"   🔹 Zoskupujem riadky podľa času...")
                        before_count = len(ordered)
                        
                        # Vytvoríme dict pre agregáciu
                        agg_dict = {}
                        for col in ordered.columns:
                            if col == "Čas":
                                continue  # Čas je groupby kľúč
                            elif col == "aFRR+_up_Volume(MW)":
                                # Pre Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "aFRR+_up_Price(MW/ISP)":
                                # Pre Price použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "aFRR-_Down_Volume(MW)":
                                # Pre Down Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "aFRR-_down_Price(MW/ISP)":
                                # Pre Down Price použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "mFRR+_up_Volume(MW)":
                                # Pre mFRR Up Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "mFRR+_up_Price(MW/ISP)":
                                # Pre mFRR Up Price použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "mFRR-_down_Volume(MW)":
                                # Pre mFRR Down Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "mFRR-_down_Price(MW/ISP)":
                                # Pre mFRR Down Price použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(aFRR)_Marginal_Up_Standard":
                                # Pre (aFRR)_Marginal_Up_Standard použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(aFRR)_Marginal_Down_Standard":
                                # Pre (aFRR)_Marginal_Down_Standard použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(mFRR_SA)_CBMP_Up_Standard":
                                # Pre (mFRR_SA)_CBMP_Up_Standard použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(mFRR_SA)_CBMP_Down_Standard":
                                # Pre (mFRR_SA)_CBMP_Down_Standard použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(mFRR_DA)_CBMP_Up_Standard":
                                # Pre (mFRR_DA)_CBMP_Up_Standard použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(mFRR)_CBMP_Gen_Up_Standard":
                                # Pre (mFRR)_CBMP_Gen_Up_Standard použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(mFRR)_CBMP_Gen_Down_Standard":
                                # Pre (mFRR)_CBMP_Gen_Down_Standard použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            else:
                                # Pre všetky ostatné stĺpce vezmeme prvú hodnotu
                                agg_dict[col] = 'first'
                        
                        # Zoskupíme podľa času
                        grouped = ordered.groupby("Čas", as_index=False, sort=False).agg(agg_dict)
                        
                        after_count = len(grouped)
                        print(f"   ✅ Zoskupené: {before_count} riadkov → {after_count} riadkov (podľa času)")
                        
                        # Odstránime prázdne riadky
                        if "Čas" in grouped.columns:
                            grouped = grouped[grouped["Čas"].notna()]
                            grouped = grouped[grouped["Čas"].astype(str).str.strip() != ""]
                            grouped = grouped[grouped["Čas"].astype(str).str.lower() != "nan"]
                        
                        final_count = len(grouped)
                        if final_count < after_count:
                            print(f"   🧹 Odstránené prázdne riadky: {after_count} → {final_count} riadkov")
                        
                        ordered = grouped
                elif sheet_name == "DE_TenneT_GER_PT15M":
                    # Špeciálna logika pre hárok DE_TenneT_GER_PT15M
                    print(f"   📋 Hárok {sheet_name}: vytváram základné stĺpce")
                    
                    # Mapovanie stĺpcov
                    column_map = map_columns(df_sheet.columns)
                    renamed = df_sheet.rename(columns=column_map)
                    
                    # Vytvoríme nový DataFrame
                    result_df = pd.DataFrame(index=df_sheet.index)
                    
                    # 1. Stĺpec Čas - z ISP(UTC)
                    if "Čas" in renamed.columns:
                        result_df["Čas"] = renamed["Čas"]
                    else:
                        try:
                            isp_col = find_column(df_sheet, COLUMN_MAPPING["Čas"])
                            result_df["Čas"] = df_sheet[isp_col]
                        except ValueError:
                            print(f"   ⚠️ Stĺpec ISP(UTC) sa nenašiel, vytváram prázdny stĺpec Čas")
                            result_df["Čas"] = pd.NA
                    
                    # 2. Stĺpec AreaCode - už filtrované
                    if "AreaCode" in renamed.columns:
                        result_df["AreaCode"] = renamed["AreaCode"]
                    else:
                        try:
                            areacode_col = find_column(df_sheet, COLUMN_MAPPING["AreaCode"])
                            result_df["AreaCode"] = df_sheet[areacode_col]
                        except ValueError:
                            print(f"   ⚠️ Stĺpec AreaCode sa nenašiel, vytváram prázdny stĺpec AreaCode")
                            result_df["AreaCode"] = pd.NA
                    
                    # 3. Stĺpec ResolutionCode - konštantná hodnota "PT15M"
                    result_df["ResolutionCode"] = "PT15M"
                    
                    # 4. Stĺpec aFRR+_up_Volume(MW) - z Volume(MW) s filtrom
                    print(f"   🔹 Vypočítavam stĺpec 'aFRR+_up_Volume(MW)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        timehorizon_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
                        reservetype_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        direction_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        total_rows = len(df_sheet)
                        print(f"   📊 Celkový počet riadkov v df_sheet: {total_rows}")
                        
                        timehorizon_allowed = set(expand_allowed_values("TimeHorizon", ["Daily"]))
                        timehorizon_mask = df_sheet[timehorizon_col].astype(str).map(_normalize).isin(timehorizon_allowed)
                        timehorizon_count = timehorizon_mask.sum()
                        print(f"   📋 TimeHorizon='Daily': {timehorizon_count} riadkov ({timehorizon_count/total_rows*100:.1f}%)")
                        if timehorizon_count == 0:
                            unique_timehorizons = df_sheet[timehorizon_col].unique()[:10]
                            print(f"      ⚠️  Nájdené hodnoty TimeHorizon: {list(unique_timehorizons)}")
                        
                        reservetype_allowed = set(expand_allowed_values("ReserveType", ["aFRR"]))
                        reservetype_norm = df_sheet[reservetype_col].astype(str).map(_normalize)
                        reservetype_mask = reservetype_norm.isin(reservetype_allowed)
                        reservetype_mask |= reservetype_norm.str.contains("automatic frequency restoration reserve", case=False, na=False)
                        reservetype_count = reservetype_mask.sum()
                        print(f"   📋 ReserveType='aFRR': {reservetype_count} riadkov ({reservetype_count/total_rows*100:.1f}%)")
                        if reservetype_count == 0:
                            unique_reservetypes = df_sheet[reservetype_col].unique()[:10]
                            print(f"      ⚠️  Nájdené hodnoty ReserveType: {list(unique_reservetypes)}")
                        
                        typeofproduct_allowed = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask = df_sheet[typeofproduct_col].astype(str).map(_normalize).isin(typeofproduct_allowed)
                        typeofproduct_count = typeofproduct_mask.sum()
                        print(f"   📋 TypeOfProduct='Standard': {typeofproduct_count} riadkov ({typeofproduct_count/total_rows*100:.1f}%)")
                        if typeofproduct_count == 0:
                            unique_typeofproducts = df_sheet[typeofproduct_col].unique()[:10]
                            print(f"      ⚠️  Nájdené hodnoty TypeOfProduct: {list(unique_typeofproducts)}")
                        
                        direction_allowed = set(expand_allowed_values("Direction", ["Up"]))
                        direction_mask = df_sheet[direction_col].astype(str).map(_normalize).isin(direction_allowed)
                        direction_count = direction_mask.sum()
                        print(f"   📋 Direction='Up': {direction_count} riadkov ({direction_count/total_rows*100:.1f}%)")
                        if direction_count == 0:
                            unique_directions = df_sheet[direction_col].unique()[:10]
                            print(f"      ⚠️  Nájdené hodnoty Direction: {list(unique_directions)}")
                        
                        reservesource_allowed = set(expand_allowed_values("ReserveSource", ["Generation"]))
                        reservesource_mask = df_sheet[reservesource_col].astype(str).map(_normalize).isin(reservesource_allowed)
                        reservesource_count = reservesource_mask.sum()
                        print(f"   📋 ReserveSource='Generation': {reservesource_count} riadkov ({reservesource_count/total_rows*100:.1f}%)")
                        if reservesource_count == 0:
                            unique_reservesources = df_sheet[reservesource_col].unique()[:10]
                            print(f"      ⚠️  Nájdené hodnoty ReserveSource: {list(unique_reservesources)}")
                        
                        combined_mask = timehorizon_mask & reservetype_mask & typeofproduct_mask & direction_mask & reservesource_mask
                        combined_count = combined_mask.sum()
                        print(f"   📋 Kombinovaná maska (všetky podmienky): {combined_count} riadkov")
                        
                        result_volume = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask.any():
                            result_volume.loc[combined_mask] = df_sheet.loc[combined_mask, volume_col]
                            non_null_count = result_volume.loc[combined_mask].notna().sum()
                            print(f"   ✅ DOPLNENÉ Volume: {non_null_count} riadkov s hodnotami (z {combined_count} spĺňajúcich podmienky)")
                            if non_null_count < combined_count:
                                print(f"      ⚠️  {combined_count - non_null_count} riadkov má prázdnu hodnotu v Volume(MW)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                            print(f"   🔍 Diagnostika:")
                            print(f"      - TimeHorizon='Daily': {timehorizon_count} riadkov")
                            print(f"      - ReserveType='aFRR': {reservetype_count} riadkov")
                            print(f"      - TypeOfProduct='Standard': {typeofproduct_count} riadkov")
                            print(f"      - Direction='Up': {direction_count} riadkov")
                            print(f"      - ReserveSource='Generation': {reservesource_count} riadkov")
                        
                        result_df["aFRR+_up_Volume(MW)"] = result_volume
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'aFRR+_up_Volume(MW)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'aFRR+_up_Volume(MW)'")
                        result_df["aFRR+_up_Volume(MW)"] = pd.NA
                    
                    # 5. Stĺpec aFRR+_Up_Price(MW/ISP) - z Price(MW/ISP) s rovnakými filtrami
                    print(f"   🔹 Vypočítavam stĺpec 'aFRR+_Up_Price(MW/ISP)' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre Volume
                        price_col = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        
                        result_price = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask.any():
                            result_price.loc[combined_mask] = df_sheet.loc[combined_mask, price_col]
                            non_null_count = result_price.loc[combined_mask].notna().sum()
                            print(f"   ✅ DOPLNENÉ Price: {non_null_count} riadkov s hodnotami (z {combined_count} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["aFRR+_Up_Price(MW/ISP)"] = result_price
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'aFRR+_Up_Price(MW/ISP)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'aFRR+_Up_Price(MW/ISP)'")
                        result_df["aFRR+_Up_Price(MW/ISP)"] = pd.NA
                    
                    # 6. Stĺpec aFRR-_Down_Volume(MW) - z Volume(MW) s filtrom Direction = "Down"
                    print(f"   🔹 Vypočítavam stĺpec 'aFRR-_Down_Volume(MW)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce (použijeme rovnaké ako predtým, len zmeníme Direction)
                        timehorizon_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
                        reservetype_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        direction_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col_down = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky (Direction = "Down")
                        timehorizon_allowed_down = set(expand_allowed_values("TimeHorizon", ["Daily"]))
                        timehorizon_mask_down = df_sheet[timehorizon_col_down].astype(str).map(_normalize).isin(timehorizon_allowed_down)
                        
                        reservetype_allowed_down = set(expand_allowed_values("ReserveType", ["aFRR"]))
                        reservetype_norm_down = df_sheet[reservetype_col_down].astype(str).map(_normalize)
                        reservetype_mask_down = reservetype_norm_down.isin(reservetype_allowed_down)
                        reservetype_mask_down |= reservetype_norm_down.str.contains("automatic frequency restoration reserve", case=False, na=False)
                        
                        typeofproduct_allowed_down = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask_down = df_sheet[typeofproduct_col_down].astype(str).map(_normalize).isin(typeofproduct_allowed_down)
                        
                        direction_allowed_down = set(expand_allowed_values("Direction", ["Down"]))
                        direction_mask_down = df_sheet[direction_col_down].astype(str).map(_normalize).isin(direction_allowed_down)
                        
                        reservesource_allowed_down = set(expand_allowed_values("ReserveSource", ["Generation"]))
                        reservesource_mask_down = df_sheet[reservesource_col_down].astype(str).map(_normalize).isin(reservesource_allowed_down)
                        
                        combined_mask_down = timehorizon_mask_down & reservetype_mask_down & typeofproduct_mask_down & direction_mask_down & reservesource_mask_down
                        combined_count_down = combined_mask_down.sum()
                        
                        result_volume_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_down.any():
                            result_volume_down.loc[combined_mask_down] = df_sheet.loc[combined_mask_down, volume_col_down]
                            non_null_count = result_volume_down.loc[combined_mask_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ Down Volume: {non_null_count} riadkov s hodnotami (z {combined_count_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Down Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["aFRR-_Down_Volume(MW)"] = result_volume_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'aFRR-_Down_Volume(MW)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'aFRR-_Down_Volume(MW)'")
                        result_df["aFRR-_Down_Volume(MW)"] = pd.NA
                    
                    # 7. Stĺpec aFRR-_Down_Price(MW/ISP) - z Price(MW/ISP) s rovnakými filtrami ako Down Volume
                    print(f"   🔹 Vypočítavam stĺpec 'aFRR-_Down_Price(MW/ISP)' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre Down Volume
                        price_col_down = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        
                        result_price_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_down.any():
                            result_price_down.loc[combined_mask_down] = df_sheet.loc[combined_mask_down, price_col_down]
                            non_null_count = result_price_down.loc[combined_mask_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ Down Price: {non_null_count} riadkov s hodnotami (z {combined_count_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Down Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["aFRR-_Down_Price(MW/ISP)"] = result_price_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'aFRR-_Down_Price(MW/ISP)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'aFRR-_Down_Price(MW/ISP)'")
                        result_df["aFRR-_Down_Price(MW/ISP)"] = pd.NA
                    
                    # 8. Stĺpec mFRR+_Up_Volume(MW) - z Volume(MW) s filtrom ReserveType = "mFRR"
                    print(f"   🔹 Vypočítavam stĺpec 'mFRR+_Up_Volume(MW)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        timehorizon_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
                        reservetype_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        direction_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col_mfrr = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col_mfrr = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        timehorizon_allowed_mfrr = set(expand_allowed_values("TimeHorizon", ["Daily"]))
                        timehorizon_mask_mfrr = df_sheet[timehorizon_col_mfrr].astype(str).map(_normalize).isin(timehorizon_allowed_mfrr)
                        
                        reservetype_allowed_mfrr = set(expand_allowed_values("ReserveType", ["mFRR"]))
                        reservetype_norm_mfrr = df_sheet[reservetype_col_mfrr].astype(str).map(_normalize)
                        reservetype_mask_mfrr = reservetype_norm_mfrr.isin(reservetype_allowed_mfrr)
                        reservetype_mask_mfrr |= reservetype_norm_mfrr.str.contains("manual frequency restoration reserve", case=False, na=False)
                        
                        typeofproduct_allowed_mfrr = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask_mfrr = df_sheet[typeofproduct_col_mfrr].astype(str).map(_normalize).isin(typeofproduct_allowed_mfrr)
                        
                        direction_allowed_mfrr = set(expand_allowed_values("Direction", ["Up"]))
                        direction_mask_mfrr = df_sheet[direction_col_mfrr].astype(str).map(_normalize).isin(direction_allowed_mfrr)
                        
                        reservesource_allowed_mfrr = set(expand_allowed_values("ReserveSource", ["Generation"]))
                        reservesource_mask_mfrr = df_sheet[reservesource_col_mfrr].astype(str).map(_normalize).isin(reservesource_allowed_mfrr)
                        
                        combined_mask_mfrr = timehorizon_mask_mfrr & reservetype_mask_mfrr & typeofproduct_mask_mfrr & direction_mask_mfrr & reservesource_mask_mfrr
                        combined_count_mfrr = combined_mask_mfrr.sum()
                        
                        result_volume_mfrr = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr.any():
                            result_volume_mfrr.loc[combined_mask_mfrr] = df_sheet.loc[combined_mask_mfrr, volume_col_mfrr]
                            non_null_count = result_volume_mfrr.loc[combined_mask_mfrr].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR Up Volume: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR Up Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR+_Up_Volume(MW)"] = result_volume_mfrr
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'mFRR+_Up_Volume(MW)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'mFRR+_Up_Volume(MW)'")
                        result_df["mFRR+_Up_Volume(MW)"] = pd.NA
                    
                    # 9. Stĺpec mFRR+_Up_Price(MW/ISP) - z Price(MW/ISP) s rovnakými filtrami ako mFRR Up Volume
                    print(f"   🔹 Vypočítavam stĺpec 'mFRR+_Up_Price(MW/ISP)' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre mFRR Up Volume
                        price_col_mfrr = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        
                        result_price_mfrr = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr.any():
                            result_price_mfrr.loc[combined_mask_mfrr] = df_sheet.loc[combined_mask_mfrr, price_col_mfrr]
                            non_null_count = result_price_mfrr.loc[combined_mask_mfrr].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR Up Price: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR Up Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR+_Up_Price(MW/ISP)"] = result_price_mfrr
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'mFRR+_Up_Price(MW/ISP)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'mFRR+_Up_Price(MW/ISP)'")
                        result_df["mFRR+_Up_Price(MW/ISP)"] = pd.NA
                    
                    # 10. Stĺpec mFRR-_Down_Volume(MW) - z Volume(MW) s filtrom Direction = "Down"
                    print(f"   🔹 Vypočítavam stĺpec 'mFRR-_Down_Volume(MW)' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce (použijeme rovnaké ako pre mFRR Up, len zmeníme Direction)
                        timehorizon_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TimeHorizon"])
                        reservetype_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        direction_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["Direction"])
                        reservesource_col_mfrr_down = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveSource"])
                        volume_col_mfrr_down = find_column(df_sheet, COLUMN_MAPPING["Volume(MW)"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky (Direction = "Down")
                        timehorizon_allowed_mfrr_down = set(expand_allowed_values("TimeHorizon", ["Daily"]))
                        timehorizon_mask_mfrr_down = df_sheet[timehorizon_col_mfrr_down].astype(str).map(_normalize).isin(timehorizon_allowed_mfrr_down)
                        
                        reservetype_allowed_mfrr_down = set(expand_allowed_values("ReserveType", ["mFRR"]))
                        reservetype_norm_mfrr_down = df_sheet[reservetype_col_mfrr_down].astype(str).map(_normalize)
                        reservetype_mask_mfrr_down = reservetype_norm_mfrr_down.isin(reservetype_allowed_mfrr_down)
                        reservetype_mask_mfrr_down |= reservetype_norm_mfrr_down.str.contains("manual frequency restoration reserve", case=False, na=False)
                        
                        typeofproduct_allowed_mfrr_down = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask_mfrr_down = df_sheet[typeofproduct_col_mfrr_down].astype(str).map(_normalize).isin(typeofproduct_allowed_mfrr_down)
                        
                        direction_allowed_mfrr_down = set(expand_allowed_values("Direction", ["Down"]))
                        direction_mask_mfrr_down = df_sheet[direction_col_mfrr_down].astype(str).map(_normalize).isin(direction_allowed_mfrr_down)
                        
                        reservesource_allowed_mfrr_down = set(expand_allowed_values("ReserveSource", ["Generation"]))
                        reservesource_mask_mfrr_down = df_sheet[reservesource_col_mfrr_down].astype(str).map(_normalize).isin(reservesource_allowed_mfrr_down)
                        
                        combined_mask_mfrr_down = timehorizon_mask_mfrr_down & reservetype_mask_mfrr_down & typeofproduct_mask_mfrr_down & direction_mask_mfrr_down & reservesource_mask_mfrr_down
                        combined_count_mfrr_down = combined_mask_mfrr_down.sum()
                        
                        result_volume_mfrr_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_down.any():
                            result_volume_mfrr_down.loc[combined_mask_mfrr_down] = df_sheet.loc[combined_mask_mfrr_down, volume_col_mfrr_down]
                            non_null_count = result_volume_mfrr_down.loc[combined_mask_mfrr_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR Down Volume: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR Down Volume: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR-_Down_Volume(MW)"] = result_volume_mfrr_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'mFRR-_Down_Volume(MW)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'mFRR-_Down_Volume(MW)'")
                        result_df["mFRR-_Down_Volume(MW)"] = pd.NA
                    
                    # 11. Stĺpec mFRR-_Down_Price(MW/ISP) - z Price(MW/ISP) s rovnakými filtrami ako mFRR Down Volume
                    print(f"   🔹 Vypočítavam stĺpec 'mFRR-_Down_Price(MW/ISP)' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre mFRR Down Volume
                        price_col_mfrr_down = find_column(df_sheet, COLUMN_MAPPING["Price(MW/ISP)"])
                        
                        result_price_mfrr_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_down.any():
                            result_price_mfrr_down.loc[combined_mask_mfrr_down] = df_sheet.loc[combined_mask_mfrr_down, price_col_mfrr_down]
                            non_null_count = result_price_mfrr_down.loc[combined_mask_mfrr_down].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR Down Price: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_down} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR Down Price: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["mFRR-_Down_Price(MW/ISP)"] = result_price_mfrr_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte 'mFRR-_Down_Price(MW/ISP)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec 'mFRR-_Down_Price(MW/ISP)'")
                        result_df["mFRR-_Down_Price(MW/ISP)"] = pd.NA
                    
                    # 12. Stĺpec (aFRR)_Average_Up_Standard - z NotSpecifiedUpPrice s filtrom
                    print(f"   🔹 Vypočítavam stĺpec '(aFRR)_Average_Up_Standard' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        reservetype_col_avg = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_avg = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        pricetype_col_avg = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["PriceType"])
                        price_col_avg = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedUpPrice"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        total_rows_avg = len(df_sheet)
                        print(f"   📊 Celkový počet riadkov v df_sheet: {total_rows_avg}")
                        
                        reservetype_allowed = set(expand_allowed_values("ReserveType", ["aFRR"]))
                        reservetype_norm = df_sheet[reservetype_col_avg].astype(str).map(_normalize)
                        reservetype_mask = reservetype_norm.isin(reservetype_allowed)
                        reservetype_mask |= reservetype_norm.str.contains("automatic frequency restoration reserve", case=False, na=False)
                        reservetype_count = reservetype_mask.sum()
                        print(f"   📋 ReserveType='aFRR': {reservetype_count} riadkov ({reservetype_count/total_rows_avg*100:.1f}%)")
                        if reservetype_count == 0:
                            unique_reservetypes = df_sheet[reservetype_col_avg].unique()[:10]
                            print(f"      ⚠️  Nájdené hodnoty ReserveType: {list(unique_reservetypes)}")
                        
                        typeofproduct_allowed = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask = df_sheet[typeofproduct_col_avg].astype(str).map(_normalize).isin(typeofproduct_allowed)
                        typeofproduct_count = typeofproduct_mask.sum()
                        print(f"   📋 TypeOfProduct='Standard': {typeofproduct_count} riadkov ({typeofproduct_count/total_rows_avg*100:.1f}%)")
                        if typeofproduct_count == 0:
                            unique_typeofproducts = df_sheet[typeofproduct_col_avg].unique()[:10]
                            print(f"      ⚠️  Nájdené hodnoty TypeOfProduct: {list(unique_typeofproducts)}")
                        
                        pricetype_allowed = set(expand_allowed_values("PriceType", ["AVERAGE"]))
                        pricetype_mask = df_sheet[pricetype_col_avg].astype(str).map(_normalize).isin(pricetype_allowed)
                        pricetype_count = pricetype_mask.sum()
                        print(f"   📋 PriceType='AVERAGE': {pricetype_count} riadkov ({pricetype_count/total_rows_avg*100:.1f}%)")
                        if pricetype_count == 0:
                            unique_pricetypes = df_sheet[pricetype_col_avg].unique()[:10]
                            print(f"      ⚠️  Nájdené hodnoty PriceType: {list(unique_pricetypes)}")
                        
                        combined_mask_avg = reservetype_mask & typeofproduct_mask & pricetype_mask
                        combined_count_avg = combined_mask_avg.sum()
                        print(f"   📋 Kombinovaná maska (všetky podmienky): {combined_count_avg} riadkov")
                        
                        result_avg = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_avg.any():
                            result_avg.loc[combined_mask_avg] = df_sheet.loc[combined_mask_avg, price_col_avg]
                            non_null_count = result_avg.loc[combined_mask_avg].notna().sum()
                            print(f"   ✅ DOPLNENÉ Average Up: {non_null_count} riadkov s hodnotami (z {combined_count_avg} spĺňajúcich podmienky)")
                            if non_null_count < combined_count_avg:
                                print(f"      ⚠️  {combined_count_avg - non_null_count} riadkov má prázdnu hodnotu v NotSpecifiedUpPrice")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Average Up: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                            print(f"   🔍 Diagnostika:")
                            print(f"      - ReserveType='aFRR': {reservetype_count} riadkov")
                            print(f"      - TypeOfProduct='Standard': {typeofproduct_count} riadkov")
                            print(f"      - PriceType='AVERAGE': {pricetype_count} riadkov")
                        
                        result_df["(aFRR)_Average_Up_Standard"] = result_avg
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(aFRR)_Average_Up_Standard)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(aFRR)_Average_Up_Standard)'")
                        result_df["(aFRR)_Average_Up_Standard"] = pd.NA
                    
                    # 13. Stĺpec (aFRR)_Average_Down_Standard - z NotSpecifiedDownPrice s rovnakými filtrami
                    print(f"   🔹 Vypočítavam stĺpec '(aFRR)_Average_Down_Standard' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre Average Up
                        price_col_avg_down = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedDownPrice"])
                        
                        result_avg_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_avg.any():
                            result_avg_down.loc[combined_mask_avg] = df_sheet.loc[combined_mask_avg, price_col_avg_down]
                            non_null_count = result_avg_down.loc[combined_mask_avg].notna().sum()
                            print(f"   ✅ DOPLNENÉ Average Down: {non_null_count} riadkov s hodnotami (z {combined_count_avg} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ Average Down: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["(aFRR)_Average_Down_Standard"] = result_avg_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(aFRR)_Average_Down_Standard)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(aFRR)_Average_Down_Standard)'")
                        result_df["(aFRR)_Average_Down_Standard"] = pd.NA
                    
                    # 14. Stĺpec (mFRR_SA)_CBMP_Up_Standard - z NotSpecifiedUpPrice s filtrom
                    print(f"   🔹 Vypočítavam stĺpec '(mFRR_SA)_CBMP_Up_Standard' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        reservetype_col_mfrr_sa = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_mfrr_sa = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        pricetype_col_mfrr_sa = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["PriceType"])
                        price_col_mfrr_sa = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedUpPrice"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        total_rows_mfrr_sa = len(df_sheet)
                        print(f"   📊 Celkový počet riadkov v df_sheet: {total_rows_mfrr_sa}")
                        
                        reservetype_allowed = set(expand_allowed_values("ReserveType", ["mFRR SA"]))
                        reservetype_norm = df_sheet[reservetype_col_mfrr_sa].astype(str).map(_normalize)
                        reservetype_mask = reservetype_norm.isin(reservetype_allowed)
                        reservetype_mask |= reservetype_norm.str.contains("manual frequency restoration reserve scheduled activation", case=False, na=False)
                        reservetype_count = reservetype_mask.sum()
                        print(f"   📋 ReserveType='mFRR SA': {reservetype_count} riadkov ({reservetype_count/total_rows_mfrr_sa*100:.1f}%)")
                        if reservetype_count == 0:
                            unique_reservetypes = df_sheet[reservetype_col_mfrr_sa].unique()[:10]
                            print(f"      ⚠️  Nájdené hodnoty ReserveType: {list(unique_reservetypes)}")
                        
                        typeofproduct_allowed = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask = df_sheet[typeofproduct_col_mfrr_sa].astype(str).map(_normalize).isin(typeofproduct_allowed)
                        typeofproduct_count = typeofproduct_mask.sum()
                        print(f"   📋 TypeOfProduct='Standard': {typeofproduct_count} riadkov ({typeofproduct_count/total_rows_mfrr_sa*100:.1f}%)")
                        if typeofproduct_count == 0:
                            unique_typeofproducts = df_sheet[typeofproduct_col_mfrr_sa].unique()[:10]
                            print(f"      ⚠️  Nájdené hodnoty TypeOfProduct: {list(unique_typeofproducts)}")
                        
                        pricetype_allowed = set(expand_allowed_values("PriceType", ["CBMP"]))
                        pricetype_mask = df_sheet[pricetype_col_mfrr_sa].astype(str).map(_normalize).isin(pricetype_allowed)
                        pricetype_count = pricetype_mask.sum()
                        print(f"   📋 PriceType='CBMP': {pricetype_count} riadkov ({pricetype_count/total_rows_mfrr_sa*100:.1f}%)")
                        if pricetype_count == 0:
                            unique_pricetypes = df_sheet[pricetype_col_mfrr_sa].unique()[:10]
                            print(f"      ⚠️  Nájdené hodnoty PriceType: {list(unique_pricetypes)}")
                        
                        combined_mask_mfrr_sa = reservetype_mask & typeofproduct_mask & pricetype_mask
                        combined_count_mfrr_sa = combined_mask_mfrr_sa.sum()
                        print(f"   📋 Kombinovaná maska (všetky podmienky): {combined_count_mfrr_sa} riadkov")
                        
                        result_mfrr_sa = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_sa.any():
                            result_mfrr_sa.loc[combined_mask_mfrr_sa] = df_sheet.loc[combined_mask_mfrr_sa, price_col_mfrr_sa]
                            non_null_count = result_mfrr_sa.loc[combined_mask_mfrr_sa].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR SA CBMP Up: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_sa} spĺňajúcich podmienky)")
                            if non_null_count < combined_count_mfrr_sa:
                                print(f"      ⚠️  {combined_count_mfrr_sa - non_null_count} riadkov má prázdnu hodnotu v NotSpecifiedUpPrice")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR SA CBMP Up: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                            print(f"   🔍 Diagnostika:")
                            print(f"      - ReserveType='mFRR SA': {reservetype_count} riadkov")
                            print(f"      - TypeOfProduct='Standard': {typeofproduct_count} riadkov")
                            print(f"      - PriceType='CBMP': {pricetype_count} riadkov")
                        
                        result_df["(mFRR_SA)_CBMP_Up_Standard"] = result_mfrr_sa
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(mFRR_SA)_CBMP_Up_Standard)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(mFRR_SA)_CBMP_Up_Standard)'")
                        result_df["(mFRR_SA)_CBMP_Up_Standard"] = pd.NA
                    
                    # 15. Stĺpec (mFRR_SA)_CBMP_Down_Standard - z NotSpecifiedDownPrice s rovnakými filtrami
                    print(f"   🔹 Vypočítavam stĺpec '(mFRR_SA)_CBMP_Down_Standard' pre hárok {sheet_name}...")
                    try:
                        # Použijeme rovnakú masku ako pre mFRR SA CBMP Up
                        price_col_mfrr_sa_down = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedDownPrice"])
                        
                        result_mfrr_sa_down = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_sa.any():
                            result_mfrr_sa_down.loc[combined_mask_mfrr_sa] = df_sheet.loc[combined_mask_mfrr_sa, price_col_mfrr_sa_down]
                            non_null_count = result_mfrr_sa_down.loc[combined_mask_mfrr_sa].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR SA CBMP Down: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_sa} spĺňajúcich podmienky)")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR SA CBMP Down: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                        
                        result_df["(mFRR_SA)_CBMP_Down_Standard"] = result_mfrr_sa_down
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(mFRR_SA)_CBMP_Down_Standard)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(mFRR_SA)_CBMP_Down_Standard)'")
                        result_df["(mFRR_SA)_CBMP_Down_Standard"] = pd.NA
                    
                    # 16. Stĺpec (mFRR_DA)_CBMP_Up_Standard - z NotSpecifiedUpPrice s filtrom
                    print(f"   🔹 Vypočítavam stĺpec '(mFRR_DA)_CBMP_Up_Standard' pre hárok {sheet_name}...")
                    try:
                        # Nájdeme potrebné stĺpce
                        reservetype_col_mfrr_da = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["ReserveType"])
                        typeofproduct_col_mfrr_da = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["TypeOfProduct"])
                        pricetype_col_mfrr_da = find_column(df_sheet, FIELD_COLUMN_CANDIDATES["PriceType"])
                        price_col_mfrr_da = find_column(df_sheet, COLUMN_MAPPING["NotSpecifiedUpPrice"])
                        
                        # Vytvoríme masku pre riadky, ktoré spĺňajú podmienky
                        total_rows_mfrr_da = len(df_sheet)
                        print(f"   📊 Celkový počet riadkov v df_sheet: {total_rows_mfrr_da}")
                        
                        reservetype_allowed = set(expand_allowed_values("ReserveType", ["mFRR DA"]))
                        reservetype_norm = df_sheet[reservetype_col_mfrr_da].astype(str).map(_normalize)
                        reservetype_mask = reservetype_norm.isin(reservetype_allowed)
                        reservetype_mask |= reservetype_norm.str.contains("manual frequency restoration reserve direct activation", case=False, na=False)
                        reservetype_count = reservetype_mask.sum()
                        print(f"   📋 ReserveType='mFRR DA': {reservetype_count} riadkov ({reservetype_count/total_rows_mfrr_da*100:.1f}%)")
                        if reservetype_count == 0:
                            unique_reservetypes = df_sheet[reservetype_col_mfrr_da].unique()[:10]
                            print(f"      ⚠️  Nájdené hodnoty ReserveType: {list(unique_reservetypes)}")
                        
                        typeofproduct_allowed = set(expand_allowed_values("TypeOfProduct", ["Standard"]))
                        typeofproduct_mask = df_sheet[typeofproduct_col_mfrr_da].astype(str).map(_normalize).isin(typeofproduct_allowed)
                        typeofproduct_count = typeofproduct_mask.sum()
                        print(f"   📋 TypeOfProduct='Standard': {typeofproduct_count} riadkov ({typeofproduct_count/total_rows_mfrr_da*100:.1f}%)")
                        if typeofproduct_count == 0:
                            unique_typeofproducts = df_sheet[typeofproduct_col_mfrr_da].unique()[:10]
                            print(f"      ⚠️  Nájdené hodnoty TypeOfProduct: {list(unique_typeofproducts)}")
                        
                        pricetype_allowed = set(expand_allowed_values("PriceType", ["CBMP"]))
                        pricetype_mask = df_sheet[pricetype_col_mfrr_da].astype(str).map(_normalize).isin(pricetype_allowed)
                        pricetype_count = pricetype_mask.sum()
                        print(f"   📋 PriceType='CBMP': {pricetype_count} riadkov ({pricetype_count/total_rows_mfrr_da*100:.1f}%)")
                        if pricetype_count == 0:
                            unique_pricetypes = df_sheet[pricetype_col_mfrr_da].unique()[:10]
                            print(f"      ⚠️  Nájdené hodnoty PriceType: {list(unique_pricetypes)}")
                        
                        combined_mask_mfrr_da = reservetype_mask & typeofproduct_mask & pricetype_mask
                        combined_count_mfrr_da = combined_mask_mfrr_da.sum()
                        print(f"   📋 Kombinovaná maska (všetky podmienky): {combined_count_mfrr_da} riadkov")
                        
                        result_mfrr_da = pd.Series(pd.NA, index=df_sheet.index, dtype=object)
                        if combined_mask_mfrr_da.any():
                            result_mfrr_da.loc[combined_mask_mfrr_da] = df_sheet.loc[combined_mask_mfrr_da, price_col_mfrr_da]
                            non_null_count = result_mfrr_da.loc[combined_mask_mfrr_da].notna().sum()
                            print(f"   ✅ DOPLNENÉ mFRR DA CBMP Up: {non_null_count} riadkov s hodnotami (z {combined_count_mfrr_da} spĺňajúcich podmienky)")
                            if non_null_count < combined_count_mfrr_da:
                                print(f"      ⚠️  {combined_count_mfrr_da - non_null_count} riadkov má prázdnu hodnotu v NotSpecifiedUpPrice")
                        else:
                            print(f"   ⚠️ NEDOPLNENÉ mFRR DA CBMP Up: Žiadne riadky nespĺňajú VŠETKY podmienky súčasne")
                            print(f"   🔍 Diagnostika:")
                            print(f"      - ReserveType='mFRR DA': {reservetype_count} riadkov")
                            print(f"      - TypeOfProduct='Standard': {typeofproduct_count} riadkov")
                            print(f"      - PriceType='CBMP': {pricetype_count} riadkov")
                        
                        result_df["(mFRR_DA)_CBMP_Up_Standard"] = result_mfrr_da
                    except (ValueError, KeyError) as e:
                        print(f"   ⚠️ CHYBA pri výpočte '(mFRR_DA)_CBMP_Up_Standard)': {e}")
                        print(f"   ⚠️ Vytváram prázdny stĺpec '(mFRR_DA)_CBMP_Up_Standard)'")
                        result_df["(mFRR_DA)_CBMP_Up_Standard"] = pd.NA
                    
                    ordered = result_df
                    columns_to_use = ["Čas", "AreaCode", "ResolutionCode", "aFRR+_up_Volume(MW)", "aFRR+_Up_Price(MW/ISP)", "aFRR-_Down_Volume(MW)", "aFRR-_Down_Price(MW/ISP)", "mFRR+_Up_Volume(MW)", "mFRR+_Up_Price(MW/ISP)", "mFRR-_Down_Volume(MW)", "mFRR-_Down_Price(MW/ISP)", "(aFRR)_Average_Up_Standard", "(aFRR)_Average_Down_Standard", "(mFRR_SA)_CBMP_Up_Standard", "(mFRR_SA)_CBMP_Down_Standard", "(mFRR_DA)_CBMP_Up_Standard"]
                    
                    # Odstránime prázdne riadky PRED zoskupovaním - riadky kde je Čas prázdny
                    if "Čas" in ordered.columns:
                        before_filter = len(ordered)
                        ordered = ordered[ordered["Čas"].notna()]
                        ordered = ordered[ordered["Čas"].astype(str).str.strip() != ""]
                        ordered = ordered[ordered["Čas"].astype(str).str.lower() != "nan"]
                        after_filter = len(ordered)
                        if after_filter < before_filter:
                            print(f"   🧹 Odstránené prázdne riadky (pred zoskupovaním): {before_filter} → {after_filter} riadkov")
                    
                    # Zoskupenie riadkov podľa času - ak majú rovnaký čas, zlúčime hodnoty
                    if "Čas" in ordered.columns and len(ordered) > 0:
                        print(f"   🔹 Zoskupujem riadky podľa času...")
                        before_count = len(ordered)
                        
                        # Vytvoríme dict pre agregáciu
                        agg_dict = {}
                        for col in ordered.columns:
                            if col == "Čas":
                                continue  # Čas je groupby kľúč
                            elif col == "aFRR+_up_Volume(MW)":
                                # Pre Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "aFRR+_Up_Price(MW/ISP)":
                                # Pre Price použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "aFRR-_Down_Volume(MW)":
                                # Pre Down Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "aFRR-_Down_Price(MW/ISP)":
                                # Pre Down Price použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "mFRR+_Up_Volume(MW)":
                                # Pre mFRR Up Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "mFRR+_Up_Price(MW/ISP)":
                                # Pre mFRR Up Price použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "mFRR-_Down_Volume(MW)":
                                # Pre mFRR Down Volume použijeme sum (súčet)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'sum'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "mFRR-_Down_Price(MW/ISP)":
                                # Pre mFRR Down Price použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(aFRR)_Average_Up_Standard":
                                # Pre Average Up použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(aFRR)_Average_Down_Standard":
                                # Pre Average Down použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(mFRR_SA)_CBMP_Up_Standard":
                                # Pre mFRR SA CBMP Up použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(mFRR_SA)_CBMP_Down_Standard":
                                # Pre mFRR SA CBMP Down použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            elif col == "(mFRR_DA)_CBMP_Up_Standard":
                                # Pre mFRR DA CBMP Up použijeme first (prvá hodnota)
                                if pd.api.types.is_numeric_dtype(ordered[col]):
                                    agg_dict[col] = 'first'
                                else:
                                    agg_dict[col] = 'first'
                            else:
                                # Pre všetky ostatné stĺpce vezmeme prvú hodnotu
                                agg_dict[col] = 'first'
                        
                        # Zoskupíme podľa času
                        grouped = ordered.groupby("Čas", as_index=False, sort=False).agg(agg_dict)
                        
                        after_count = len(grouped)
                        print(f"   ✅ Zoskupené: {before_count} riadkov → {after_count} riadkov (podľa času)")
                        
                        # Odstránime prázdne riadky
                        if "Čas" in grouped.columns:
                            grouped = grouped[grouped["Čas"].notna()]
                            grouped = grouped[grouped["Čas"].astype(str).str.strip() != ""]
                            grouped = grouped[grouped["Čas"].astype(str).str.lower() != "nan"]
                        
                        final_count = len(grouped)
                        if final_count < after_count:
                            print(f"   🧹 Odstránené prázdne riadky: {after_count} → {final_count} riadkov")
                        
                        ordered = grouped
                else:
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

                    # Vypočítame a pridáme stĺpec mFRR+_Up_Volume(MW)_Specific
                    if "mFRR+_Up_Volume(MW)_Specific" in OUTPUT_COLUMNS:
                        renamed["mFRR+_Up_Volume(MW)_Specific"] = calculate_mfrr_down_volume_specific(df_sheet)

                    # Vypočítame a pridáme stĺpec mFRR+_Up_Price(MW/ISP)_Specific
                    if "mFRR+_Up_Price(MW/ISP)_Specific" in OUTPUT_COLUMNS:
                        renamed["mFRR+_Up_Price(MW/ISP)_Specific"] = calculate_mfrr_down_price_specific(df_sheet)

                    # Vypočítame a pridáme stĺpec mFRR+_down_Volume(MW)_Standard
                    if "mFRR+_down_Volume(MW)_Standard" in OUTPUT_COLUMNS:
                        renamed["mFRR+_down_Volume(MW)_Standard"] = calculate_mfrr_down_volume_standard(df_sheet)

                    # Vypočítame a pridáme stĺpec mFRR-_down_Volume(MW)_Standard
                    if "mFRR-_down_Volume(MW)_Standard" in OUTPUT_COLUMNS:
                        renamed["mFRR-_down_Volume(MW)_Standard"] = calculate_mfrr_down_volume_standard(df_sheet)

                    # Vypočítame a pridáme stĺpec mFRR-_down_Price(MW/ISP)_Standard
                    if "mFRR-_down_Price(MW/ISP)_Standard" in OUTPUT_COLUMNS:
                        renamed["mFRR-_down_Price(MW/ISP)_Standard"] = calculate_mfrr_down_price_standard(df_sheet)

                    # Vypočítame a pridáme stĺpec mFRR+_up_Volume(MW)_Standard
                    if "mFRR+_up_Volume(MW)_Standard" in OUTPUT_COLUMNS:
                        renamed["mFRR+_up_Volume(MW)_Standard"] = calculate_mfrr_up_volume_standard(df_sheet)

                    # Vypočítame a pridáme stĺpec mFRR+_up_Price(MW/ISP)_Standard
                    if "mFRR+_up_Price(MW/ISP)_Standard" in OUTPUT_COLUMNS:
                        renamed["mFRR+_up_Price(MW/ISP)_Standard"] = calculate_mfrr_up_price_standard(df_sheet)

                    # Pre hárok CZ_PT15M pridáme špeciálne stĺpce (aFRR)_Average_Up_Standard, (aFRR)_Average_down_Standard a (mFRR)_Marginal_Up
                    if "PT15M" in sheet_name and sheet_name != "DE_TenneT_GER_PT15M":
                        renamed["(aFRR)_Average_Up_Standard"] = calculate_afrr_average(df_sheet)
                        renamed["(aFRR)_Average_down_Standard"] = calculate_afrr_average_down(df_sheet)
                        renamed["(mFRR)_Marginal_Up"] = calculate_mfrr_average_up(df_sheet)
                        columns_to_use = OUTPUT_COLUMNS[:3] + ["(aFRR)_Average_Up_Standard", "(aFRR)_Average_down_Standard", "(mFRR)_Marginal_Up"]  # Prvé 3 stĺpce + nové stĺpce
                        print(f"   📋 Hárok {sheet_name}: používam prvé 3 stĺpce + (aFRR)_Average_Up_Standard + (aFRR)_Average_down_Standard + (mFRR)_Marginal_Up")
                    elif sheet_name == "DE_TenneT_GER_PT15M":
                        # Pre DE_TenneT_GER_PT15M použijeme len prvé 3 stĺpce, ostatné budeme dopĺňať podľa inštrukcií
                        columns_to_use = OUTPUT_COLUMNS[:3]  # Len prvé 3 stĺpce
                        print(f"   📋 Hárok {sheet_name}: používam len prvé 3 stĺpce (Čas, AreaCode, ResolutionCode)")
                    else:
                        columns_to_use = OUTPUT_COLUMNS
                    
                    missing_cols = [col for col in columns_to_use if col not in renamed.columns]
                    if missing_cols:
                        print("   ⚠️ Chýbajúce stĺpce – vytváram prázdne:")
                        for col in missing_cols:
                            print(f"      - {col}")
                            renamed[col] = pd.NA

                    ordered = renamed.reindex(columns=columns_to_use)
                    
                    # Zoskupenie riadkov podľa času - ak majú rovnaký čas, zlúčime hodnoty z aFRR stĺpcov a (mFRR)_Marginal_Up
                    if "Čas" in ordered.columns:
                        # Stĺpce, ktoré chceme zlúčiť pre rovnaký čas (agregácia súčtom)
                        afrr_columns = [
                            "aFRR+_up_Volume(MW)",
                            "aFRR+_up_Price(MW/ISP)",
                            "aFRR-_down_Volume(MW)",
                            "aFRR-_down_Price(MW/ISP)",
                            "(mFRR)_Marginal_Up"
                        ]
                        
                        # Zistíme, ktoré z týchto stĺpcov skutočne existujú
                        existing_afrr_cols = [col for col in afrr_columns if col in ordered.columns]
                        
                        if existing_afrr_cols:
                            print(f"   🔹 Zoskupujem riadky podľa času a zlúčim hodnoty z aFRR stĺpcov...")
                            before_count = len(ordered)
                            
                            # Optimalizovaná agregácia - používame pandas built-in funkcie kde je to možné
                            # Pre aFRR stĺpce: zlúčime hodnoty (sum pre čísla, alebo prvá hodnota ak je len jedna)
                            # Pre ostatné stĺpce: vezmeme prvú hodnotu
                            
                            # Vytvoríme dict pre agregáciu - používame efektívnejšie metódy
                            agg_dict = {}
                            for col in ordered.columns:
                                if col == "Čas":
                                    continue  # Čas je groupby kľúč
                                elif col in existing_afrr_cols:
                                    # Pre aFRR stĺpce použijeme sum pre čísla, first pre ostatné
                                    if pd.api.types.is_numeric_dtype(ordered[col]):
                                        agg_dict[col] = 'sum'  # Pandas sum je rýchlejší ako custom funkcia
                                    else:
                                        agg_dict[col] = 'first'
                                else:
                                    # Pre ostatné stĺpce vezmeme prvú hodnotu
                                    agg_dict[col] = 'first'
                            
                            # Zoskupíme podľa času - pandas groupby je optimalizovaný
                            grouped = ordered.groupby("Čas", as_index=False, sort=False).agg(agg_dict)
                            
                            after_count = len(grouped)
                            print(f"   ✅ Zoskupené: {before_count} riadkov → {after_count} riadkov (podľa času)")
                            
                            ordered = grouped
                
                # Vytvorenie bezpečného názvu hárku (max 31 znakov, bez duplicít a neplatných znakov)
                # Excel nepodporuje tieto znaky v názvoch hárkov: [ ] * ? : / \
                invalid_chars = ['[', ']', '*', '?', ':', '/', '\\']
                safe_sheet_name = sheet_name[:31]
                for char in invalid_chars:
                    safe_sheet_name = safe_sheet_name.replace(char, '_')
                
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
                
                # Kontrola, či názov nie je prázdny (po odstránení neplatných znakov)
                if not safe_sheet_name.strip():
                    safe_sheet_name = "Sheet1"

                print(f"   👉 Ukladám hárok '{safe_sheet_name}' ({len(ordered)} riadkov)…")
                try:
                    # Kontrola, či DataFrame má správnu štruktúru pre Excel
                    # Excel vyžaduje aspoň jednu bunku - musí mať aspoň jeden riadok a jeden stĺpec
                    if len(ordered.columns) == 0:
                        # Nemá žiadne stĺpce - pridáme jeden prázdny stĺpec
                        ordered = pd.DataFrame({"": [""] * max(1, len(ordered))})
                    if len(ordered) == 0:
                        # Nemá žiadne riadky - pridáme jeden prázdny riadok
                        if len(ordered.columns) > 0:
                            empty_row = {col: "" for col in ordered.columns}
                            ordered = pd.concat([ordered, pd.DataFrame([empty_row])], ignore_index=True)
                        else:
                            ordered = pd.DataFrame({"": [""]})
                    
                    # Zoraďujeme podľa stĺpca Čas od najstaršieho po najnovší (ak stĺpec existuje)
                    if "Čas" in ordered.columns and len(ordered) > 0:
                        try:
                            # Skúsime zoradiť - ak je Čas dátum/čas, použijeme to, inak lexikograficky
                            ordered = ordered.sort_values(by="Čas", ascending=True, na_position='last')
                            print(f"   📅 Zoradené podľa Času: od najstaršieho po najnovší")
                        except Exception as sort_error:
                            print(f"   ⚠️ Nepodarilo sa zoradiť podľa Času: {sort_error}")
                    
                    # Uložíme hárok do Excelu
                    # Použijeme try-except pre lepšie spracovanie chýb
                    try:
                        ordered.to_excel(writer, sheet_name=safe_sheet_name, index=False)
                    except Exception as write_error:
                        # Ak sa nepodarí uložiť hárok, vypíšeme detailnejšiu chybovú správu
                        print(f"   ❌ CHYBA pri ukladaní hárku '{safe_sheet_name}': {write_error}")
                        print(f"   📊 Debug info - DataFrame shape: {ordered.shape}")
                        print(f"   📊 Debug info - Columns: {list(ordered.columns)}")
                        raise
                except ValueError as e:
                    if "already exists" in str(e).lower() or "duplicate" in str(e).lower():
                        raise ValueError(
                            f"Duplicitný názov hárku '{safe_sheet_name}'. "
                            f"Skúste upraviť ROW_RULES, aby mali hárky jedinečné názvy."
                        ) from e
                    raise
                print(f"   ✅ Hárok '{safe_sheet_name}' uložený")
            
            # `with` statement automaticky zavrie a uloží súbor
            # Kontrola sa vykoná po opustení `with` bloku
        
        # Po opustení `with` bloku sa súbor automaticky uložil
        print(f"💾 Excel súbor bol uložený: {actual_output_excel}")
        if file_is_open:
            print(f"ℹ️  Súbor bol uložený pod alternatívnym názvom, pretože pôvodný súbor bol otvorený.")
        print(f"🔍 DIAGNOSTIKA: Začínam kontrolu a formátovanie súboru...")
        
    except Exception as main_error:
        # Ak nastala chyba počas hlavného spracovania (v ExcelWriter bloku), uložíme ju do txt súboru
        save_error_to_file(main_error, output_excel)
        raise  # Znovu vyvoláme chybu, aby ju program mohol správne spracovať
    
    # Pokračujeme s formátovaním súboru (mimo ExcelWriter bloku)
    try:
        # Kontrola, či sa súbor skutočne vytvoril a má správnu veľkosť
        import time
        print(f"🔍 DIAGNOSTIKA: Čakám 0.1s na správne zapísanie súboru na disk...")
        time.sleep(0.1)  # Krátke oneskorenie, aby sa súbor správne zapísal na disk
        print(f"🔍 DIAGNOSTIKA: Kontrolujem existenciu súboru...")
        
        if not actual_output_excel.exists():
            raise RuntimeError(f"❌ Excel súbor sa nevytvoril: {actual_output_excel}")
        
        print(f"🔍 DIAGNOSTIKA: Súbor existuje, kontrolujem veľkosť...")
        file_size = actual_output_excel.stat().st_size
        if file_size == 0:
            raise RuntimeError(
                f"❌ Excel súbor je prázdny (0 bytov): {actual_output_excel}\n"
                f"💡 Možné príčiny:\n"
                f"   - Chyba pri zápise súboru\n"
                f"   - Prázdne hárky bez dát\n"
                f"   - Problém s oprávneniami"
            )
        
        print(f"✅ Excel súbor má veľkosť: {file_size} bytov")
        
        # Skúsim overiť, či je súbor platný Excel súbor a zároveň naformátujem hlavičky
        try:
            print(f"🔍 DIAGNOSTIKA: Importujem openpyxl...")
            import openpyxl
            from openpyxl.styles import PatternFill, Font, Alignment
            from openpyxl.utils import get_column_letter

            print(f"🔍 DIAGNOSTIKA: Načítavam Excel súbor pomocou openpyxl (môže to trvať pre veľké súbory)...")
            print(f"🔍 DIAGNOSTIKA: Veľkosť súboru: {file_size / (1024*1024):.2f} MB")
            
            # OPTIMALIZÁCIA: Pridáme časovač pre načítanie súboru
            import time
            load_start_time = time.perf_counter()
            
            # OPTIMALIZÁCIA KROK 1: Používame optimalizované načítanie súboru
            # keep_vba=False, keep_links=False zrýchli načítanie pre veľké súbory
            test_wb = openpyxl.load_workbook(
                actual_output_excel,
                read_only=False,  # Potrebujeme zápis pre formátovanie
                data_only=False,   # Necháme vzorce (ak sú)
                keep_vba=False,   # Nepotrebujeme VBA - zrýchli načítanie
                keep_links=False  # Nepotrebujeme externé odkazy - zrýchli načítanie
            )
            
            load_end_time = time.perf_counter()
            load_time = load_end_time - load_start_time
            print(f"🔍 DIAGNOSTIKA: Excel súbor úspešne načítaný za {load_time:.2f} sekúnd")
            print(f"🔍 DIAGNOSTIKA: Počet hárkov: {len(test_wb.worksheets)}")
            
            # Vypíšeme informácie o hárkoch
            for idx, ws in enumerate(test_wb.worksheets, 1):
                print(f"🔍 DIAGNOSTIKA:   Hárok {idx}: '{ws.title}' - {ws.max_row} riadkov, {ws.max_column} stĺpcov")
            
            # Stĺpce, ktoré NESMÚ mať formát čísla
            excluded_columns = {"Čas", "AreaCode", "ResolutionCode"}

            # Funkcia na rozdelenie názvu stĺpca na dva riadky
            def split_column_name(name: str) -> str:
                """Rozdelí názov stĺpca inteligentne na dva riadky."""
                if not name or "_" not in name:
                    return name
                
                # Hľadáme posledný podčiarkovník pred "Volume" alebo "Price"
                import re
                
                # Ak obsahuje "Volume" alebo "Price", rozdelíme pred nimi
                volume_match = re.search(r'_(Volume|Price)', name)
                if volume_match:
                    split_pos = volume_match.start()
                    first_part = name[:split_pos]
                    second_part = name[split_pos + 1:]  # Odstránime podčiarkovník
                    return f"{first_part}\n{second_part}"
                
                # Ak nie, rozdelíme na poslednom podčiarkovníku
                last_underscore = name.rfind('_')
                if last_underscore > 0:
                    first_part = name[:last_underscore]
                    second_part = name[last_underscore + 1:]
                    return f"{first_part}\n{second_part}"
                
                return name

            # Nastavenie štýlu pre hlavičky – tmavšia zelená pozadie, tučné písmo, zalomený text
            print(f"🔍 DIAGNOSTIKA: Nastavujem štýly pre hlavičky...")
            header_fill = PatternFill(start_color="538235", end_color="538235", fill_type="solid")
            header_font = Font(bold=True, color="000000")  # Čierny text
            header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

            print(f"🔍 DIAGNOSTIKA: Začínam formátovanie hárkov (môže to trvať pre veľké súbory)...")
            for idx, ws in enumerate(test_wb.worksheets, 1):
                print(f"🔍 DIAGNOSTIKA: Formátujem hárok {idx}/{len(test_wb.worksheets)}: '{ws.title}'...")
                # Zafarbíme a naformátujeme prvý riadok (hlavičku)
                header_row = ws[1]
                if header_row:
                    # Najprv nastavíme výšku riadku
                    ws.row_dimensions[1].height = 30  # Zvýšená výška pre lepšiu čitateľnosť
                    
                    header_cells = list(header_row)
                    total_header_cols = len(header_cells)
                    print(f"🔍 DIAGNOSTIKA: Formátujem hlavičky (počet stĺpcov: {total_header_cols})...")
                    for cell_idx, cell in enumerate(header_cells, 1):
                        if cell_idx % 50 == 0:  # Výpis každých 50 stĺpcov
                            print(f"🔍 DIAGNOSTIKA: Formátujem stĺpec {cell_idx}/{total_header_cols}...")
                        # Rozdelíme názov stĺpca na dva riadky
                        if cell.value:
                            cell.value = split_column_name(str(cell.value))
                        cell.fill = header_fill
                        cell.font = header_font
                        cell.alignment = header_align

                # Automatické nastavenie šírky stĺpcov podľa najdlhšej hodnoty
                print(f"🔍 DIAGNOSTIKA: Nastavujem šírky stĺpcov a formát čísel (môže to trvať)...")
                
                # OPTIMALIZÁCIA KROK 2: Používame iter_cols() namiesto list(ws.columns)
                # iter_cols() je efektívnejšie, lebo nenačítava všetky bunky do pamäte naraz
                max_row = ws.max_row
                max_col = ws.max_column
                total_cols = max_col
                print(f"🔍 DIAGNOSTIKA: Celkový počet stĺpcov na formátovanie: {total_cols}")
                
                # OPTIMALIZÁCIA KROK 5: Pre veľké súbory kontrolujeme len vzorku riadkov namiesto všetkých
                # Toto výrazne zrýchli výpočet šírky stĺpcov pre súbory s 200k+ riadkami
                sample_size = min(10, max_row)  # Skontrolujeme len prvých 10 riadkov alebo všetky, ak je ich menej
                use_sampling = max_row > 10  # Použijeme vzorkovanie len ak je viac ako 10 riadkov
                if use_sampling:
                    print(f"🔍 DIAGNOSTIKA: Hárok má {max_row} riadkov - používam optimalizáciu: kontrolujem len prvých {sample_size} riadkov pre šírku stĺpcov")
                
                # OPTIMALIZÁCIA KROK 2: Používame iter_cols() namiesto list(ws.columns)
                for col_idx in range(1, max_col + 1):
                    if col_idx % 20 == 0:  # Výpis každých 20 stĺpcov
                        print(f"🔍 DIAGNOSTIKA: Spracovávam stĺpec {col_idx}/{total_cols}...")
                    
                    max_length = 0
                    column_letter = get_column_letter(col_idx)
                    
                    # Načítame hlavičku (prvý riadok)
                    header_cell = ws.cell(row=1, column=col_idx)
                    column_name = str(header_cell.value).split('\n')[0] if header_cell.value else ""  # Prvý riadok hlavičky
                    
                    # OPTIMALIZÁCIA KROK 5: Vypočítame šírku stĺpca na základe vzorky riadkov
                    # Vždy kontrolujeme hlavičku (ktorá môže byť najdlhšia)
                    if header_cell.value is not None:
                        header_length = len(str(header_cell.value))
                        if header_length > max_length:
                            max_length = header_length
                    
                    # Ak používame vzorkovanie, kontrolujeme len prvých N riadkov
                    if use_sampling:
                        # Kontrolujeme len vzorku riadkov (prvých sample_size)
                        for row_idx in range(1, sample_size + 1):  # Začíname od 1 (hlavička už máme)
                            cell = ws.cell(row=row_idx, column=col_idx)
                            value = cell.value
                            if value is not None:
                                length = len(str(value))
                                if length > max_length:
                                    max_length = length
                    else:
                        # Pre malé súbory kontrolujeme všetky riadky
                        for row_idx in range(1, max_row + 1):
                            cell = ws.cell(row=row_idx, column=col_idx)
                            value = cell.value
                            if value is not None:
                                length = len(str(value))
                                if length > max_length:
                                    max_length = length
                    
                    # Nastavíme šírku stĺpca
                    if max_length > 0:
                        ws.column_dimensions[column_letter].width = min(max_length + 2, 60)
                    
                    # Formátovanie čísel - vždy sa vykoná
                    # Zistíme, či je stĺpec číselný (nie je v excluded_columns)
                    is_numeric_column = column_name not in excluded_columns and column_name.strip() != ""
                    
                    # Nastavíme formát čísla pre číselné stĺpce (bez zmeny hodnôt alebo šírky)
                    if is_numeric_column:
                        # OPTIMALIZÁCIA KROK 2: Používame iter_rows() namiesto col[1:]
                        for row_idx in range(2, max_row + 1):  # Začíname od riadku 2 (preskočíme hlavičku)
                                cell = ws.cell(row=row_idx, column=col_idx)
                                value = cell.value
                                if value is not None:
                                    try:
                                        # Ak je hodnota číslo, nastavíme len formát (bez zmeny hodnoty)
                                        if isinstance(value, (int, float)):
                                            cell.number_format = '#,##0.00'  # Formát čísla s desatinnými miestami
                                        # Ak je hodnota string reprezentujúci číslo, skúsime ho konvertovať
                                        elif isinstance(value, str) and value.strip():
                                            # Skúsime konvertovať na float (podporuje aj desatinné čiarky/body)
                                            try:
                                                float_value = float(value.replace(',', '.'))
                                                cell.value = float_value  # Aktualizujeme hodnotu na číslo
                                                cell.number_format = '#,##0.00'
                                            except ValueError:
                                                pass  # Nie je číslo, ponecháme ako text
                                    except (ValueError, AttributeError):
                                        pass  # Ak sa nedá konvertovať, ponecháme pôvodný formát

            # Uložíme zmeny (formátovanie) a zavrieme zošit
            print(f"🔍 DIAGNOSTIKA: Ukladám formátované zmeny do súboru (môže to trvať pre veľké súbory)...")
            test_wb.save(actual_output_excel)
            print(f"🔍 DIAGNOSTIKA: Zmeny uložené, zatváram zošit...")
            test_wb.close()
            
            # Explicitné uvoľnenie zdrojov - dôležité pre správne ukončenie programu z konzoly
            print(f"🔍 DIAGNOSTIKA: Uvoľňujem zdroje (del test_wb)...")
            del test_wb
            print(f"🔍 DIAGNOSTIKA: Spúšťam garbage collection...")
            gc.collect()  # Vynútenie garbage collection pre uvoľnenie všetkých zdrojov
            print(f"🔍 DIAGNOSTIKA: Garbage collection dokončený")

            print(f"✅ Excel súbor je platný, otvoriťeľný a hlavičky boli naformátované")
        except Exception as validation_error:
            # Uložíme varovanie do txt súboru
            save_error_to_file(validation_error, output_excel)
            print(f"⚠️  VAROVANIE: Súbor sa podarilo vytvoriť, ale nemohol som ho validovať alebo naformátovať: {validation_error}")
            print(f"💡 Skúste súbor otvoriť manuálne. Ak nefunguje, môže byť poškodený.")
            print(f"📝 Detailná chybová správa bola uložená do txt súboru.")
    
    except PermissionError as e:
        # Uložíme chybu do txt súboru
        save_error_to_file(e, output_excel)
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
            f"   - Spustite program ako administrátor (ak je problém s oprávneniami)\n\n"
            f"📝 Detailná chybová správa bola uložená do txt súboru."
        ) from e
    except Exception as e:
        # Uložíme chybu do txt súboru
        save_error_to_file(e, output_excel)
        # Pre iné chyby pri zápise
        if "Permission denied" in str(e) or "errno 13" in str(e).lower():
            raise PermissionError(
                f"❌ CHYBA 13: Problém s oprávneniami pri zápise do súboru:\n"
                f"   {output_excel}\n\n"
                f"💡 Zatvorte súbor, ak je otvorený, alebo zvoľte inú cestu.\n\n"
                f"📝 Detailná chybová správa bola uložená do txt súboru."
            ) from e
        raise

    print(f"🔍 DIAGNOSTIKA: Končím funkciu convert_csv_to_excel...")
    
    # Ukončíme časovač a vypíšeme celkový čas
    end_time = time.perf_counter()
    elapsed_time = end_time - start_time
    hours = int(elapsed_time // 3600)
    minutes = int((elapsed_time % 3600) // 60)
    seconds = elapsed_time % 60
    
    print("\n" + "=" * 80)
    print("⏱️  ČASOVAČ: Výsledky merania času spracovania dát")
    print("=" * 80)
    if hours > 0:
        print(f"   ⏱️  Celkový čas: {hours}h {minutes}m {seconds:.2f}s ({elapsed_time:.2f} sekúnd)")
    elif minutes > 0:
        print(f"   ⏱️  Celkový čas: {minutes}m {seconds:.2f}s ({elapsed_time:.2f} sekúnd)")
    else:
        print(f"   ⏱️  Celkový čas: {seconds:.2f} sekúnd")
    print("=" * 80)
    
    print("\n✅ HOTOVO – Excel so všetkými hárkami uložený")
    print("=" * 80)
    
    # Zabezpečíme, že všetky výstupy sú zapísané a zdroje uvoľnené
    print(f"🔍 DIAGNOSTIKA: Flushujem stdout a stderr...")
    sys.stdout.flush()
    sys.stderr.flush()
    print(f"🔍 DIAGNOSTIKA: Spúšťam finálny garbage collection...")
    gc.collect()  # Finálne uvoľnenie všetkých zdrojov pred ukončením
    print(f"🔍 DIAGNOSTIKA: Finálny garbage collection dokončený")


# ============================================================================
# GUI
# ============================================================================

def run_gui() -> None:
    """Jednoduché okno: vybrať CSV, vybrať výstupný Excel, spustiť konverziu alebo automatické spracovanie."""
    if tk is None or threading is None:
        print("❌ GUI nie je dostupný - tkinter alebo threading nie je nainštalovaný")
        print("📦 Pre GUI nainštalujte tkinter (obvykle je súčasťou Pythonu)")
        sys.exit(1)
    
    # Type guard - po kontrole vieme, že tk nie je None
    assert tk is not None, "tkinter musí byť dostupný"
    assert threading is not None, "threading musí byť dostupný"

    # Premenné pre automatické spracovanie
    auto_processing_active = False
    auto_timer_id = None
    output_path_fixed = None
    processing_in_progress = False
    last_completion_time = None
    next_run_time = None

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

            # predvyplň výstup: rovnaký priečinok ako prvý súbor + 'Predaj_energie_Výstup.xlsx'
            if paths:
                p = Path(paths[0])
                default_out = p.parent / "Predaj_energie_Výstup.xlsx"
                entry_output.delete(0, END)
                entry_output.insert(0, str(default_out))
    
    def choose_folder():
        """Vyberie priečinok - program automaticky nájde všetky CSV súbory v ňom a podpriečinkoch."""
        folder = filedialog.askdirectory(
            title="Vyber priečinok (nájde všetky CSV súbory v priečinku a podpriečinkoch)"
        )
        if folder:
            entry_input.delete(0, END)
            entry_input.insert(0, folder)
            
            # predvyplň výstup: rovnaký priečinok + 'Predaj_energie_Výstup.xlsx'
            p = Path(folder)
            default_out = p / "Predaj_energie_Výstup.xlsx"
            entry_output.delete(0, END)
            entry_output.insert(0, str(default_out))

    def choose_output():
        nonlocal output_path_fixed
        path = filedialog.asksaveasfilename(
            title="Kam uložiť Excel (vyberte raz pre automatické spracovanie)",
            defaultextension=".xlsx",
            filetypes=[("Excel súbory", "*.xlsx"), ("Všetky súbory", "*.*")],
        )
        if path:
            entry_output.delete(0, END)
            entry_output.insert(0, path)
            output_path_fixed = Path(path)
            print(f"📁 Výstupné miesto nastavené na: {output_path_fixed}")

    def run_conversion():
        in_paths_str = entry_input.get().strip()
        out_path = entry_output.get().strip()

        if not in_paths_str:
            messagebox.showerror("Chyba", "Prosím, vyber aspoň jeden vstupný CSV súbor alebo priečinok.")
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

    def update_time_labels():
        """Aktualizuje zobrazenie časov v GUI."""
        nonlocal last_completion_time, next_run_time
        
        completion_text = "Posledné dokončenie: -"
        if last_completion_time:
            completion_text = f"Posledné dokončenie: {last_completion_time.strftime('%H:%M:%S')}"
        
        next_text = "Ďalšie spustenie: -"
        if next_run_time:
            next_text = f"Ďalšie spustenie: {next_run_time.strftime('%H:%M:%S')}"
        
        completion_label.config(text=completion_text)
        next_run_label.config(text=next_text)

    def process_folder_automatically():
        """Spracuje všetky CSV súbory v zvolenom priečinku a uloží do nastaveného výstupu."""
        nonlocal output_path_fixed, processing_in_progress, last_completion_time
        
        # Kontrola, či už prebieha spracovanie
        if processing_in_progress:
            print(f"⏸ Preskakujem cyklus - predchádzajúce spracovanie ešte prebieha: {datetime.datetime.now()}")
            return
        
        in_paths_str = entry_input.get().strip()
        out_path = entry_output.get().strip()

        if not in_paths_str:
            status_label.config(text="❌ Chyba: Nie je vybraný priečinok", fg="red")
            return
        
        # Použijeme nastavený výstup alebo ten z GUI
        if output_path_fixed:
            out_path = str(output_path_fixed)
        elif not out_path:
            status_label.config(text="❌ Chyba: Nie je nastavený výstupný súbor", fg="red")
            return
        else:
            output_path_fixed = Path(out_path)

        try:
            in_path = Path(in_paths_str)
            if not in_path.exists():
                status_label.config(text="❌ Chyba: Priečinok neexistuje", fg="red")
                return
            
            if not in_path.is_dir():
                status_label.config(text="❌ Chyba: Cesta nie je priečinok", fg="red")
                return

            # Nastavíme flag, že spracovanie prebieha
            processing_in_progress = True
            status_label.config(text="🔄 Spracovávam súbory...", fg="blue")
            root.update()
            print(f"🔄 Začínam spracovanie: {datetime.datetime.now()}")
            
            # Spustíme konverziu v samostatnom vlákne, aby GUI nezmrzlo
            def conversion_thread():
                nonlocal processing_in_progress, last_completion_time
                try:
                    convert_csv_to_excel([in_path], Path(out_path))
                    completion_time = datetime.datetime.now()
                    last_completion_time = completion_time
                    
                    # Aktualizujeme GUI
                    root.after(0, lambda: status_label.config(
                        text=f"✅ Hotovo: {completion_time.strftime('%H:%M:%S')}", 
                        fg="green"
                    ))
                    root.after(0, update_time_labels)
                    root.after(0, schedule_after_completion)
                    
                    print(f"✅ Automatické spracovanie dokončené: {completion_time}")
                except Exception as exc:
                    error_msg = str(exc)
                    root.after(0, lambda: status_label.config(
                        text=f"❌ Chyba: {error_msg[:50]}...", 
                        fg="red"
                    ))
                    print(f"❌ Chyba pri automatickom spracovaní: {exc}")
                finally:
                    # Vždy nastavíme flag na False po dokončení (aj pri chybe)
                    processing_in_progress = False
                    print(f"✅ Spracovanie dokončené, flag resetovaný: {datetime.datetime.now()}")
            
            # threading je už overené v run_gui() na začiatku, ale pre istotu kontrolujeme
            if threading is None:
                # Fallback - spustíme priamo (menej ideálne, ale funkčné)
                conversion_thread()
            else:
                thread = threading.Thread(target=conversion_thread, daemon=True)
                thread.start()
            
        except Exception as exc:
            processing_in_progress = False  # Reset pri chybe
            status_label.config(text=f"❌ Chyba: {str(exc)[:50]}...", fg="red")
            print(f"❌ Chyba: {exc}")

    def schedule_after_completion():
        """Naplánuje ďalšie spustenie po dokončení predchádzajúceho + interval."""
        nonlocal auto_timer_id, next_run_time, processing_in_progress
        
        if not auto_processing_active:
            return
        
        # Ak práve prebieha spracovanie, počkáme a skontrolujeme znova o 10 sekúnd
        if processing_in_progress:
            print(f"⏸ Spracovanie prebieha, kontrolujem znova o 10 sekúnd: {datetime.datetime.now()}")
            auto_timer_id = root.after(10000, schedule_after_completion)  # 10 sekúnd = 10000 ms
            return
        
        # Načítame interval z GUI
        try:
            interval_minutes = float(entry_interval.get().strip())
            if interval_minutes <= 0:
                interval_minutes = 60  # Predvolená hodnota
        except (ValueError, AttributeError):
            interval_minutes = 60  # Predvolená hodnota
        
        # Vypočítame čas ďalšieho spustenia (od teraz + interval)
        next_run_time = datetime.datetime.now() + datetime.timedelta(minutes=interval_minutes)
        interval_ms = int(interval_minutes * 60 * 1000)
        
        # Aktualizujeme GUI
        update_time_labels()
        status_label.config(text=f"⏰ Ďalšie spustenie: {next_run_time.strftime('%H:%M:%S')}", fg="blue")
        
        # Naplánujeme ďalšie spustenie
        auto_timer_id = root.after(interval_ms, schedule_next_run)
        print(f"⏰ Naplánované ďalšie spustenie: {next_run_time} (o {interval_minutes} minút)")

    def schedule_next_run():
        """Naplánuje ďalšie spustenie - kontroluje, či môže spustiť spracovanie."""
        nonlocal auto_timer_id, processing_in_progress
        
        if not auto_processing_active:
            return
        
        # Ak práve prebieha spracovanie, počkáme a skontrolujeme znova o 10 sekúnd
        if processing_in_progress:
            print(f"⏸ Spracovanie prebieha, kontrolujem znova o 10 sekúnd: {datetime.datetime.now()}")
            auto_timer_id = root.after(10000, schedule_next_run)  # 10 sekúnd = 10000 ms
            status_label.config(text="⏸ Čakám na dokončenie spracovania...", fg="orange")
            return
        
        # Spustíme spracovanie
        process_folder_automatically()

    def start_auto_processing():
        """Spustí automatické spracovanie."""
        nonlocal auto_processing_active, output_path_fixed
        
        in_paths_str = entry_input.get().strip()
        out_path = entry_output.get().strip()

        if not in_paths_str:
            messagebox.showerror("Chyba", "Prosím, vyberte priečinok pre automatické spracovanie.")
            return
        
        # Nastavíme výstupné miesto (ak ešte nie je nastavené)
        if not output_path_fixed:
            if not out_path:
                messagebox.showerror("Chyba", "Prosím, vyberte výstupné miesto pre Excel súbor.")
                return
            output_path_fixed = Path(out_path)
        
        # Skontrolujeme, či je priečinok
        in_path = Path(in_paths_str)
        if not in_path.exists() or not in_path.is_dir():
            messagebox.showerror("Chyba", "Vybratá cesta nie je platný priečinok.")
            return

        auto_processing_active = True
        btn_start_auto.config(state="disabled")
        btn_stop_auto.config(state="normal")
        entry_input.config(state="readonly")
        entry_output.config(state="readonly")
        entry_interval.config(state="readonly")
        btn_folder.config(state="disabled")
        btn_output.config(state="disabled")
        
        status_label.config(text="▶ Automatické spracovanie spustené", fg="green")
        print(f"▶ Automatické spracovanie spustené: {datetime.datetime.now()}")
        print(f"📁 Priečinok: {in_path}")
        print(f"📊 Výstup: {output_path_fixed}")
        
        # Aktualizujeme zobrazenie časov
        update_time_labels()
        
        # Spustíme okamžite prvý beh
        schedule_next_run()

    def stop_auto_processing():
        """Zastaví automatické spracovanie."""
        nonlocal auto_processing_active, auto_timer_id, next_run_time
        
        auto_processing_active = False
        if auto_timer_id:
            root.after_cancel(auto_timer_id)
            auto_timer_id = None
        
        next_run_time = None
        
        btn_start_auto.config(state="normal")
        btn_stop_auto.config(state="disabled")
        entry_input.config(state="normal")
        entry_output.config(state="normal")
        entry_interval.config(state="normal")
        btn_folder.config(state="normal")
        btn_output.config(state="normal")
        
        status_label.config(text="⏸ Automatické spracovanie zastavené", fg="orange")
        update_time_labels()
        print(f"⏸ Automatické spracovanie zastavené: {datetime.datetime.now()}")

    root = tk.Tk()
    root.title("CSV → Excel konvertor (s automatickým spracovaním)")

    # layout
    root.columnconfigure(1, weight=1)

    # Vstupné súbory/priečinok
    tk.Label(root, text="Vstupný priečinok:").grid(row=0, column=0, padx=8, pady=8, sticky="w")
    entry_input = tk.Entry(root)
    entry_input.grid(row=0, column=1, padx=8, pady=8, sticky="we")
    btn_input = tk.Button(root, text="Vybrať súbory…", command=choose_input)
    btn_input.grid(row=0, column=2, padx=4, pady=8)
    btn_folder = tk.Button(root, text="Vybrať priečinok…", command=choose_folder)
    btn_folder.grid(row=0, column=3, padx=4, pady=8)
    tk.Label(root, text="(pre automatické spracovanie vyberte priečinok)", font=("Arial", 8), fg="gray").grid(row=1, column=0, columnspan=4, padx=8, pady=0, sticky="w")

    # Výstupný súbor
    tk.Label(root, text="Výstupný Excel:").grid(row=2, column=0, padx=8, pady=8, sticky="w")
    entry_output = tk.Entry(root)
    entry_output.grid(row=2, column=1, padx=8, pady=8, sticky="we")
    btn_output = tk.Button(root, text="Vybrať miesto…", command=choose_output)
    btn_output.grid(row=2, column=2, padx=8, pady=8)
    tk.Label(root, text="(vyberte raz - použije sa pre všetky automatické spracovania)", font=("Arial", 8), fg="gray").grid(row=3, column=0, columnspan=4, padx=8, pady=0, sticky="w")

    # Interval
    tk.Label(root, text="Interval (minúty):").grid(row=4, column=0, padx=8, pady=8, sticky="w")
    entry_interval = tk.Entry(root, width=10)
    entry_interval.insert(0, "60")
    entry_interval.grid(row=4, column=1, padx=8, pady=8, sticky="w")
    tk.Label(root, text="(ako často sa má program spustiť)", font=("Arial", 8), fg="gray").grid(row=5, column=0, columnspan=4, padx=8, pady=0, sticky="w")

    # Status
    status_label = tk.Label(root, text="⏸ Čaká na spustenie", fg="gray")
    status_label.grid(row=6, column=0, columnspan=4, padx=8, pady=4, sticky="w")
    
    # Časové informácie
    completion_label = tk.Label(root, text="Posledné dokončenie: -", font=("Arial", 9), fg="gray")
    completion_label.grid(row=7, column=0, columnspan=4, padx=8, pady=2, sticky="w")
    
    next_run_label = tk.Label(root, text="Ďalšie spustenie: -", font=("Arial", 9), fg="blue")
    next_run_label.grid(row=8, column=0, columnspan=4, padx=8, pady=2, sticky="w")

    # Tlačidlá
    frame_buttons = tk.Frame(root)
    frame_buttons.grid(row=9, column=0, columnspan=4, padx=8, pady=16)
    
    btn_run = tk.Button(frame_buttons, text="Spustiť konverziu (raz)", command=run_conversion)
    btn_run.pack(side=tk.LEFT, padx=4)
    
    btn_start_auto = tk.Button(frame_buttons, text="▶ Spustiť automatické spracovanie", command=start_auto_processing, bg="#90EE90")
    btn_start_auto.pack(side=tk.LEFT, padx=4)
    
    btn_stop_auto = tk.Button(frame_buttons, text="⏸ Zastaviť automatické spracovanie", command=stop_auto_processing, bg="#FFB6C1", state="disabled")
    btn_stop_auto.pack(side=tk.LEFT, padx=4)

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
        default=Path("Predaj_energie_Výstup.xlsx"),
        help="Kam uložiť Excel (predvolene 'Predaj_energie_Výstup.xlsx')",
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
        # Zabezpečíme, že všetky výstupy sú zapísané pred ukončením
        sys.stdout.flush()
        sys.stderr.flush()
        return 0
    else:
        # bez argumentov spustíme okno
        run_gui()
        return 0


if __name__ == "__main__":
    try:
        exit_code = main()
        raise SystemExit(exit_code)
    except KeyboardInterrupt:
        print("\n⚠️  Program bol prerušený používateľom")
        raise SystemExit(1)
    except Exception as e:
        print(f"\n💥 Neočakávaná chyba: {e}", file=sys.stderr)
        import traceback
        traceback.print_exc()
        raise SystemExit(1)
