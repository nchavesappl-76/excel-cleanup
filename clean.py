"""Merge messy monthly sales workbooks into one clean, deduplicated table
plus a summary and an issues log.

Usage:  python clean.py input/*.xlsx --out ventas_limpias.xlsx
"""
import argparse
import re
import sys
import unicodedata

import pandas as pd

# Map any header variant to a standard column name.
HEADER_MAP = {
    "fecha": "date", "date": "date", "fecha venta": "date",
    "ciudad": "city", "city": "city", "cliente ciudad": "city",
    "producto": "product", "product": "product", "item": "product",
    "vendedor": "seller", "seller": "seller", "asesor": "seller",
    "valor": "amount_cop", "amount (cop)": "amount_cop", "valor venta": "amount_cop",
}
CITY_CANON = {"bogota": "Bogotá", "bogota d.c.": "Bogotá", "medellin": "Medellín",
              "cali": "Cali", "barranquilla": "Barranquilla"}


def strip_accents(s):
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def key(s):
    return re.sub(r"\s+", " ", strip_accents(str(s)).strip().lower())


def find_header_row(raw):
    for i, row in raw.iterrows():
        if sum(key(v) in HEADER_MAP for v in row if pd.notna(v)) >= 3:
            return i
    raise ValueError("no recognisable header row")


def parse_amount(v):
    if pd.isna(v) or str(v).strip() == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = key(v).replace("cop", "").replace("$", "").strip()
    if s.endswith("k"):
        return float(s[:-1]) * 1000
    return float(s.replace(".", "").replace(",", ""))


def parse_date(v):
    s = str(v).strip()
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%y"):
        try:
            return pd.to_datetime(s, format=fmt)
        except ValueError:
            pass
    return pd.NaT


def title_name(s):
    return " ".join(w.capitalize() for w in str(s).split())


def load(path, issues):
    raw = pd.read_excel(path, header=None, dtype=object)
    h = find_header_row(raw)
    df = raw.iloc[h + 1:].copy()
    df.columns = [HEADER_MAP.get(key(c), key(c)) for c in raw.iloc[h]]
    df["source_file"] = path.split("/")[-1]
    df["source_row"] = df.index + 1  # Excel row number
    before = len(df)
    df = df.dropna(how="all", subset=["date", "city", "product", "seller", "amount_cop"])
    df = df[~df[["date", "city", "product", "seller", "amount_cop"]].astype(str).apply(lambda r: all(x.strip() in ("", "nan") for x in r), axis=1)]
    if before - len(df):
        issues.append((path, "-", f"{before - len(df)} blank rows removed"))
    return df


def clean(paths):
    issues = []
    df = pd.concat([load(p, issues) for p in paths], ignore_index=True)
    df["date"] = df["date"].map(parse_date)
    df["amount_cop"] = df["amount_cop"].map(parse_amount)
    df["city"] = df["city"].map(lambda c: CITY_CANON.get(key(c), title_name(c)))
    df["product"] = df["product"].map(lambda p: title_name(strip_accents(key(p))).replace("Basico", "Básico"))
    # Pick one spelling per person: prefer the variant that keeps accents.
    seller_canon = {}
    for s in df["seller"]:
        cand = title_name(re.sub(r"\s+", " ", str(s).strip()))
        best = seller_canon.get(key(s))
        if best is None or sum(ord(c) > 127 for c in cand) > sum(ord(c) > 127 for c in best):
            seller_canon[key(s)] = cand
    df["seller"] = df["seller"].map(lambda s: seller_canon[key(s)])
    bad = df[df["date"].isna() | df["amount_cop"].isna()]
    for _, r in bad.iterrows():
        issues.append((r.source_file, r.source_row, "unparseable date or amount, row excluded"))
    df = df.drop(bad.index)
    cols = ["date", "city", "product", "seller", "amount_cop"]
    dups = df.duplicated(subset=cols, keep="first")
    for _, r in df[dups].iterrows():
        issues.append((r.source_file, r.source_row, "duplicate (after standardising) removed"))
    df = df[~dups].sort_values("date").reset_index(drop=True)
    return df, issues


def write(df, issues, out):
    summary = (df.assign(month=df["date"].dt.strftime("%Y-%m"))
                 .pivot_table(index="city", columns="month", values="amount_cop", aggfunc="sum", fill_value=0, margins=True, margins_name="Total"))
    with pd.ExcelWriter(out, engine="openpyxl") as xw:
        df.to_excel(xw, sheet_name="Clean data", index=False)
        summary.to_excel(xw, sheet_name="Summary by city")
        pd.DataFrame(issues, columns=["file", "excel_row", "issue"]).to_excel(xw, sheet_name="Issues log", index=False)
        for ws in xw.book.worksheets:
            ws.freeze_panes = "B2"
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = max(12, min(40, max(len(str(c.value or "")) for c in col) + 2))
        ws = xw.book["Clean data"]
        for row in ws.iter_rows(min_row=2, min_col=1, max_col=1):
            row[0].number_format = "yyyy-mm-dd"
        for row in ws.iter_rows(min_row=2, min_col=5, max_col=5):
            row[0].number_format = "#,##0"


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("files", nargs="+")
    ap.add_argument("--out", default="ventas_limpias.xlsx")
    a = ap.parse_args()
    df, issues = clean(a.files)
    write(df, issues, a.out)
    print(f"{len(df)} clean rows, {len(issues)} issues logged -> {a.out}")


if __name__ == "__main__":
    sys.exit(main())
