"""
Full-dataset cleaner for Steam games.csv (111k rows).
- Preserves AppID, parses release dates, standardizes dtypes
- Outputs full cleaned CSV/XLSX + a 1k sample + columns JSON
"""

from __future__ import annotations
import json
import logging
from pathlib import Path
import pandas as pd
import csv
import re

# Regex for characters illegal in Excel XML: 0x00-0x08, 0x0B, 0x0C, 0x0E-0x1F
ILLEGAL_CHARACTERS_RE = re.compile(r"[\x00-\x08\x0B-\x0C\x0E-\x1F]")


def _sanitize_for_excel(value):
    if pd.isna(value):
        return value
    if isinstance(value, bytes):
        try:
            value = value.decode("utf-8", errors="ignore")
        except Exception:
            value = value.decode(errors="ignore")
    if not isinstance(value, str):
        return value
    return ILLEGAL_CHARACTERS_RE.sub("", value)


def main():
    # === 0) Paths (EDIT THIS FOLDER ONLY) ===
    base_dir = Path(r"C:\Users\ImnotJohnWick1\Downloads\steam")
    input_csv          = base_dir / "games.csv"                      # 111k rows
    output_full_csv    = base_dir / "games_cleaned_full.csv"
    output_full_xlsx   = base_dir / "games_cleaned_full.xlsx"
    output_sample_csv  = base_dir / "games_first_1000_linex.csv"
    output_columns_json= base_dir / "games_first_1000_linex_columns.json"

    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
    logging.info("Loading %s", input_csv)

    # --- 1) Read full file (keep AppID as text to avoid Excel/float issues) ---
    df = pd.read_csv(
        input_csv,
        encoding="utf-8",
        low_memory=False,
        index_col=False,
        dtype={"AppID": "string"},  # important: keep IDs as strings
        sep=",",
        quotechar='"',
        quoting=csv.QUOTE_MINIMAL,
        on_bad_lines="skip",
    )

    # --- 2) Standardize dtypes ---
    logging.info("Converting dtypes with convert_dtypes()")
    df = df.convert_dtypes()

    logging.info("Applying simple schema coercions")
    simple_numeric_columns = [
        "AppID",  # stays string; included here only if your file had numeric—but we keep it string
        "Peak CCU",
        "Required age",
        "DiscountDLC count",
        "Metacritic score",
        "Positive",
        "Negative",
        "Achievements",
        "Recommendations",
        "Average playtime forever",
        "Average playtime two weeks",
        "Median playtime forever",
        "Median playtime two weeks",
    ]
    for col in simple_numeric_columns:
        if col in df.columns and col != "AppID":
            df[col] = pd.to_numeric(df[col], errors="coerce").astype("Int64")

    if "Price" in df.columns:
        df["Price"] = pd.to_numeric(df["Price"], errors="coerce").astype("Float64")

    for col in ["Windows", "Mac", "Linux"]:
        if col in df.columns:
            as_str = df[col].astype("string").str.strip().str.lower()
            df[col] = as_str.map({
                "true": True, "false": False, "1": True, "0": False, "yes": True, "no": False
            }).astype("boolean")

    simple_text_columns = [
        "Name","Release date","Estimated owners","About the game","Supported languages",
        "Full audio languages","Reviews","Header image","Website","Support url",
        "Support email","Metacritic url","Score rank","Notes","Developers","Publishers",
        "Categories","Genres","Tags","Screenshots","Movies",
    ]
    for col in simple_text_columns:
        if col in df.columns:
            df[col] = df[col].astype("string")

    # --- 3) Parse Release date -> release_date + release_date_ddmmyyyy ---
    logging.info("Parsing Release date")
    parsed_col = "release_date"
    formatted_col = "release_date_ddmmyyyy"

    if "Release date" in df.columns:
        common_formats = [
            "%b %d, %Y",   # Oct 21, 2008
            "%B %d, %Y",   # October 21, 2008
            "%d %b %Y",    # 21 Oct 2008
            "%d %B %Y",    # 21 October 2008
            "%Y-%m-%d",    # 2008-10-21
            "%m/%d/%Y",    # 10/21/2008
            "%d/%m/%Y",    # 21/10/2008
        ]

        parsed_series = pd.Series(pd.NaT, index=df.index, dtype="datetime64[ns]")
        remaining = parsed_series.isna()

        for fmt in common_formats:
            to_parse = df.loc[remaining, "Release date"].astype("string")
            parsed_try = pd.to_datetime(to_parse, format=fmt, errors="coerce")
            good_mask = parsed_try.notna()
            if good_mask.any():
                parsed_series.loc[good_mask[good_mask].index] = parsed_try.loc[good_mask]
            remaining = parsed_series.isna()
            if not remaining.any():
                break

        if remaining.any():
            to_parse = df.loc[remaining, "Release date"].astype("string")
            parsed_generic = pd.to_datetime(to_parse, errors="coerce")
            parsed_series.loc[remaining] = parsed_generic

        df[parsed_col] = parsed_series
        df[formatted_col] = df[parsed_col].dt.strftime("%d/%m/%Y")

        parsed_ok = df[parsed_col].notna().sum()
        logging.info("Release date parsed for %d/%d rows", parsed_ok, len(df))
    else:
        logging.warning("Column 'Release date' not found; skipping date parsing")

    # --- 4) Sanitize for Excel illegal chars in all text columns ---
    text_like_cols = df.select_dtypes(include=["string", "object"]).columns
    if len(text_like_cols) > 0:
        df[text_like_cols] = df[text_like_cols].applymap(_sanitize_for_excel)

    # --- 5) Outputs ---
    logging.info("Writing 1k sample to %s", output_sample_csv)
    df.head(1000).to_csv(output_sample_csv, index=False)

    logging.info("Writing column info JSON to %s", output_columns_json)
    col_info = {}
    for col in df.columns:
        dtype = str(df[col].dtype)
        if dtype == "object":
            dtype = "string"
        col_info[col] = dtype
    with open(output_columns_json, "w", encoding="utf-8") as f:
        json.dump(col_info, f, indent=4)

    logging.info("Writing full cleaned CSV to %s", output_full_csv)
    df.to_csv(output_full_csv, index=False)

    # Excel-friendly output (prevents delimiter/quote issues in Excel)
    logging.info("Writing full cleaned Excel to %s", output_full_xlsx)
    # If you hit an engine warning, `pip install openpyxl`
    df.to_excel(output_full_xlsx, index=False)

    logging.info("All done.")


if __name__ == "__main__":
    main()
