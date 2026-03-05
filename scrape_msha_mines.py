"""
Scrape MSHA Mine Data and export to Excel organized by state.

Downloads the Mines dataset from MSHA's Open Government Initiative Portal,
then creates an Excel workbook with one sheet per state containing all mines
in that state.

Usage:
    python scrape_msha_mines.py                  # Download from MSHA and create Excel
    python scrape_msha_mines.py --local Mines.zip # Use a previously downloaded zip file
    python scrape_msha_mines.py --output out.xlsx # Custom output filename

Data source: https://arlweb.msha.gov/opengovernmentdata/ogimsha.asp
Dataset: https://arlweb.msha.gov/opengovernmentdata/DataSets/Mines.zip
"""

import argparse
import io
import os
import sys
import zipfile
import urllib.request

import pandas as pd

MINES_ZIP_URL = "https://arlweb.msha.gov/opengovernmentdata/DataSets/Mines.zip"
DEFAULT_OUTPUT = "msha_mines_by_state.xlsx"


def download_zip(url: str) -> bytes:
    """Download a zip file from the given URL."""
    print(f"Downloading {url} ...")
    req = urllib.request.Request(url, headers={
        "User-Agent": "Mozilla/5.0 (compatible; MSHA-scraper/1.0)"
    })
    with urllib.request.urlopen(req, timeout=180) as resp:
        data = resp.read()
    print(f"Downloaded {len(data) / 1024 / 1024:.1f} MB")
    return data


def parse_mines_zip(zip_bytes: bytes) -> pd.DataFrame:
    """Extract and parse the pipe-delimited mines data from a zip archive."""
    with zipfile.ZipFile(io.BytesIO(zip_bytes)) as zf:
        names = zf.namelist()
        print(f"Files in archive: {names}")
        txt_name = [n for n in names if n.lower().endswith(".txt")][0]
        with zf.open(txt_name) as f:
            df = pd.read_csv(f, sep="|", encoding="latin-1", low_memory=False)

    df.columns = df.columns.str.strip()
    print(f"Loaded {len(df):,} mine records with {len(df.columns)} columns")
    return df


def find_state_column(df: pd.DataFrame) -> str:
    """Identify the state column in the dataframe."""
    for candidate in ["STATE", "MINE_STATE"]:
        if candidate in df.columns:
            return candidate
    matches = [c for c in df.columns if "STATE" in c.upper()]
    if matches:
        return matches[0]
    raise KeyError(f"No state column found. Columns: {list(df.columns)}")


def write_excel_by_state(df: pd.DataFrame, output: str) -> None:
    """Write one Excel sheet per state, plus a summary sheet."""
    state_col = find_state_column(df)
    df[state_col] = df[state_col].astype(str).str.strip()
    states = sorted(df[state_col].dropna().unique())
    print(f"Found {len(states)} states/territories")

    # Build summary
    has_status = "CURRENT_MINE_STATUS" in df.columns
    summary_rows = []
    for state in states:
        subset = df[df[state_col] == state]
        row = {"State": state, "Total Mines": len(subset)}
        if has_status:
            active = subset["CURRENT_MINE_STATUS"].str.strip().str.upper() == "ACTIVE"
            row["Active Mines"] = int(active.sum())
        summary_rows.append(row)

    summary_df = pd.DataFrame(summary_rows)

    print(f"Writing {output} ...")
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        summary_df.to_excel(writer, sheet_name="Summary", index=False)
        for state in states:
            subset = df[df[state_col] == state]
            # Excel sheet names: max 31 chars, no special chars
            sheet_name = state[:31].replace("/", "-")
            subset.to_excel(writer, sheet_name=sheet_name, index=False)

    print(f"Done! Wrote {output} with {len(states) + 1} sheets "
          f"({os.path.getsize(output) / 1024 / 1024:.1f} MB)")


def main():
    parser = argparse.ArgumentParser(
        description="Download MSHA mine data and export to Excel by state."
    )
    parser.add_argument(
        "--local", metavar="FILE",
        help="Path to a previously downloaded Mines.zip file"
    )
    parser.add_argument(
        "--output", default=DEFAULT_OUTPUT,
        help=f"Output Excel filename (default: {DEFAULT_OUTPUT})"
    )
    args = parser.parse_args()

    if args.local:
        print(f"Reading local file: {args.local}")
        with open(args.local, "rb") as f:
            zip_bytes = f.read()
    else:
        zip_bytes = download_zip(MINES_ZIP_URL)

    df = parse_mines_zip(zip_bytes)
    write_excel_by_state(df, args.output)


if __name__ == "__main__":
    main()
