"""
Runs 01_mileage_by_state_base.sql against the TraumaSoft reporting database
and writes the result to an Excel workbook.

    python mileage_report.py                  # query the database (DSN from DB_DSN or TS_DSN)
    python mileage_report.py --csv rows.csv   # build from a CSV export of the query instead
    python mileage_report.py --out Miles.xlsx # choose the output file

Sheets: Summary (by year), By State, By Base Location, State and Base,
Detail (the query's rows) and Notes.
"""

import argparse
import os
import sys
from datetime import date
from pathlib import Path

import pandas as pd
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

try:
    from dotenv import load_dotenv

    load_dotenv(".env")
except ImportError:
    pass

HERE = Path(__file__).resolve().parent
SQL_FILE = HERE / "01_mileage_by_state_base.sql"
TABLE_STYLE = os.getenv("EXCEL_TABLE_STYLE", "TableStyleMedium9")

COLUMNS = [
    "report_year", "state", "base_location", "completed_legs", "total_miles",
    "miles_from_estimate", "miles_from_epcr", "legs_from_estimate",
    "legs_from_epcr", "legs_no_mileage",
]
MEASURES = COLUMNS[3:]
LABELS = {
    "report_year": "Year",
    "state": "State",
    "base_location": "Base Location",
    "primary_state": "Primary State",
    "completed_legs": "Completed Legs",
    "total_miles": "Total Miles",
    "miles_from_estimate": "Miles From Estimate",
    "miles_from_epcr": "Miles From ePCR",
    "legs_from_estimate": "Legs Using Estimate",
    "legs_from_epcr": "Legs Using ePCR",
    "legs_no_mileage": "Legs With No Mileage",
}


def load_rows(csv_path):
    if csv_path:
        df = pd.read_csv(csv_path)
    else:
        import pyodbc

        dsn = os.getenv("DB_DSN") or os.getenv("TS_DSN")
        if not dsn:
            sys.exit("Set DB_DSN (or TS_DSN) to the reporting database DSN, or pass --csv.")
        conn = pyodbc.connect(f"DSN={dsn};")
        try:
            df = pd.read_sql_query(SQL_FILE.read_text(encoding="utf-8"), conn)
        finally:
            conn.close()
    df.columns = [str(c).strip().lower() for c in df.columns]
    missing = [c for c in COLUMNS if c not in df.columns]
    if missing:
        sys.exit(f"The data is missing columns: {', '.join(missing)}")
    df = df[COLUMNS].copy()
    for c in MEASURES:
        df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    df["report_year"] = df["report_year"].astype(int)
    return df


def totals(df, keys):
    """Sum every measure by the given keys, largest mileage first."""
    out = df.groupby(keys, as_index=False)[MEASURES].sum()
    return out.sort_values("total_miles", ascending=False, ignore_index=True)


def with_years(df, keys):
    """One row per key, a miles column per year, then the all-year measures."""
    years = (
        df.pivot_table(index=keys, columns="report_year", values="total_miles",
                       aggfunc="sum", fill_value=0)
        .rename(columns=lambda y: f"{y} Miles")
        .reset_index()
    )
    return years.merge(totals(df, keys), on=keys).sort_values(
        "total_miles", ascending=False, ignore_index=True
    )


def primary_state(df):
    """The state each base ran the most completed legs in."""
    by = df.groupby(["base_location", "state"], as_index=False)["completed_legs"].sum()
    by = by.sort_values(["base_location", "completed_legs", "state"],
                        ascending=[True, False, True])
    top = by.drop_duplicates("base_location")
    return top.rename(columns={"state": "primary_state"})[["base_location", "primary_state"]]


def add_total_row(df, label_col):
    total = {c: df[c].sum() for c in df.columns if pd.api.types.is_numeric_dtype(df[c])}
    total[label_col] = "Total"
    return pd.concat([df, pd.DataFrame([total])], ignore_index=True)


def write_sheet(writer, df, name):
    df = df.rename(columns=LABELS)
    df.to_excel(writer, sheet_name=name, index=False)
    ws = writer.sheets[name]
    ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"
    table = Table(displayName=name.replace(" ", ""), ref=ref)
    table.tableStyleInfo = TableStyleInfo(name=TABLE_STYLE, showRowStripes=True)
    ws.add_table(table)
    ws.freeze_panes = "A2"
    for i, col in enumerate(df.columns, start=1):
        letter = get_column_letter(i)
        width = max([len(str(col))] + [len(str(v)) for v in df[col]]) + 4
        ws.column_dimensions[letter].width = min(width, 60)
        fmt = "0" if col == "Year" else "#,##0.0" if "Miles" in col else "#,##0"
        if pd.api.types.is_numeric_dtype(df[col]):
            for cell in ws[letter][1:]:
                cell.number_format = fmt


def build_workbook(df, out_path):
    summary = add_total_row(
        totals(df, ["report_year"]).sort_values("report_year").astype({"report_year": object}),
        "report_year",
    )
    by_state = add_total_row(with_years(df, ["state"]), "state")
    by_base = primary_state(df).merge(with_years(df, ["base_location"]), on="base_location")
    by_base = add_total_row(
        by_base.sort_values("total_miles", ascending=False, ignore_index=True), "base_location"
    )
    state_base = with_years(df, ["state", "base_location"]).sort_values(
        ["state", "total_miles"], ascending=[True, False], ignore_index=True
    )
    notes = pd.DataFrame(
        {
            "Note": [
                f"Generated {date.today():%Y-%m-%d} from 01_mileage_by_state_base.sql.",
                "Completed trip legs picked up in the last 4 years. The first and last years are partial.",
                "Each leg uses the CAD Estimated Mileage. A leg with no estimate uses the ePCR mileage.",
                "Legs With No Mileage have neither and add 0 miles.",
                "State is the pickup state of the leg. Base Location is the cost center of the unit.",
                "Primary State is the state where the base ran the most completed legs.",
                "A base that picks up across a state line appears under each state on the State and Base sheet.",
            ]
        }
    )
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        write_sheet(writer, summary, "Summary")
        write_sheet(writer, by_state, "By State")
        write_sheet(writer, by_base, "By Base Location")
        write_sheet(writer, state_base, "State and Base")
        write_sheet(writer, df, "Detail")
        write_sheet(writer, notes, "Notes")


def main():
    ap = argparse.ArgumentParser(description=__doc__.strip().splitlines()[0])
    ap.add_argument("--csv", help="CSV export of the query to use instead of the database")
    ap.add_argument("--out", default=f"Mileage_By_State_Base_{date.today():%Y-%m-%d}.xlsx")
    args = ap.parse_args()
    df = load_rows(args.csv)
    if df.empty:
        sys.exit("The query returned no rows.")
    build_workbook(df, args.out)
    print(f"Wrote {args.out}: {len(df)} rows, {df['total_miles'].sum():,.1f} miles")


if __name__ == "__main__":
    main()
