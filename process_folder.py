from __future__ import annotations

import os
import glob
from pathlib import Path
from typing import List, Tuple

import pandas as pd


# =========================
# Configuración (editable)
# =========================
INPUT_DIR = "data"
OUTPUT_DIR = "output"

# Columnas esperadas (típico caso freelance)
COL_CUSTOMER = "Customer"
COL_AMOUNT = "Amount"
COL_DATE = "Date"


def ensure_folders() -> None:
    Path(INPUT_DIR).mkdir(parents=True, exist_ok=True)
    Path(OUTPUT_DIR).mkdir(parents=True, exist_ok=True)


def read_excels(folder: str) -> pd.DataFrame:
    files = glob.glob(os.path.join(folder, "*.xlsx"))
    if not files:
        raise FileNotFoundError(
            f"No Excel files found in '{folder}'. Put .xlsx files inside '{INPUT_DIR}/'."
        )

    dfs: List[pd.DataFrame] = []
    for f in files:
        df = pd.read_excel(f, engine="openpyxl")
        df["__source_file"] = Path(f).name
        dfs.append(df)

    return pd.concat(dfs, ignore_index=True)


def _to_number(series: pd.Series) -> pd.Series:
    """
    Convierte a número soportando:
    - "1.234,56" (miles con punto y decimal con coma)
    - "1234.56" (decimal con punto)
    - strings con símbolos
    """
    s = series.astype(str).str.strip()

    # quitar espacios
    s = s.str.replace(" ", "", regex=False)

    # si viene formato "1.234,56" => quitar miles "." y cambiar "," por "."
    s = s.str.replace(".", "", regex=False)
    s = s.str.replace(",", ".", regex=False)

    # quitar moneda u otros símbolos comunes
    for sym in ["$", "USD", "ARS"]:
        s = s.str.replace(sym, "", regex=False).str.strip()

    return pd.to_numeric(s, errors="coerce")


def clean_data(df: pd.DataFrame) -> pd.DataFrame:
    # eliminar filas completamente vacías
    df = df.dropna(how="all")

    # quitar duplicados exactos
    df = df.drop_duplicates()

    # validar columnas mínimas
    missing = [c for c in [COL_CUSTOMER, COL_AMOUNT, COL_DATE] if c not in df.columns]
    if missing:
        raise ValueError(
            f"Missing required columns: {missing}. "
            f"Expected columns: {COL_CUSTOMER}, {COL_AMOUNT}, {COL_DATE}."
        )

    # limpiar textos
    df[COL_CUSTOMER] = df[COL_CUSTOMER].astype(str).str.strip()

    # fecha
    df[COL_DATE] = pd.to_datetime(df[COL_DATE], errors="coerce")

    # amount a número (soporta coma)
    df[COL_AMOUNT] = _to_number(df[COL_AMOUNT])

    # quitar registros inválidos
    df = df.dropna(subset=[COL_CUSTOMER, COL_DATE, COL_AMOUNT])

    # columna mes para resumen
    df["Month"] = df[COL_DATE].dt.to_period("M").astype(str)

    return df


def build_summaries(df: pd.DataFrame) -> Tuple[pd.DataFrame, pd.DataFrame]:
    summary_customer = (
        df.groupby(COL_CUSTOMER, as_index=False)[COL_AMOUNT]
        .sum()
        .sort_values(COL_AMOUNT, ascending=False)
    )

    summary_month = (
        df.groupby("Month", as_index=False)[COL_AMOUNT]
        .sum()
        .sort_values("Month", ascending=True)
    )

    return summary_customer, summary_month


def export_outputs(df: pd.DataFrame, summary_customer: pd.DataFrame, summary_month: pd.DataFrame) -> None:
    combined_path = Path(OUTPUT_DIR) / "combined_data.xlsx"
    by_customer_path = Path(OUTPUT_DIR) / "summary_by_customer.xlsx"
    by_month_path = Path(OUTPUT_DIR) / "summary_by_month.xlsx"

    df.to_excel(combined_path, index=False)
    summary_customer.to_excel(by_customer_path, index=False)
    summary_month.to_excel(by_month_path, index=False)


def main() -> None:
    ensure_folders()

    print(f"📂 Reading Excel files from: {INPUT_DIR}/")
    df = read_excels(INPUT_DIR)
    print(f"✅ Rows loaded: {len(df):,}")

    print("🧼 Cleaning data...")
    df = clean_data(df)
    print(f"✅ Rows after cleaning: {len(df):,}")

    print("📊 Creating summaries...")
    summary_customer, summary_month = build_summaries(df)

    print(f"💾 Saving outputs to: {OUTPUT_DIR}/")
    export_outputs(df, summary_customer, summary_month)

    print("🎉 Done!")
    print(f"- {OUTPUT_DIR}/combined_data.xlsx")
    print(f"- {OUTPUT_DIR}/summary_by_customer.xlsx")
    print(f"- {OUTPUT_DIR}/summary_by_month.xlsx")


if __name__ == "__main__":
    main()