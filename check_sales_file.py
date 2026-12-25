"""Check a sales file (Excel or CSV) for errors before anyone builds a report on it.

  python check_sales_file.py sales.xlsx --price "Price per Unit" --qty "Units Sold" --total "Total Sales"

Writes <name>_check.xlsx with a summary and the exact rows to look at. The input is never changed.
"""
import argparse
from pathlib import Path

import pandas as pd
from openpyxl.styles import Font, PatternFill


def load(path):
    path = Path(path)
    return pd.read_csv(path) if path.suffix.lower() == ".csv" else pd.read_excel(path)


def check_duplicates(df):
    mask = df.duplicated(keep="first")
    return [("Duplicate rows", "Rows identical to an earlier row", mask)] if mask.any() else []


def check_missing(df):
    return [("Missing values", f"'{c}' is empty", df[c].isna()) for c in df if df[c].isna().any()]


def check_numbers_as_text(df):
    found = []
    for c in df.columns[[not pd.api.types.is_numeric_dtype(t) and not pd.api.types.is_datetime64_any_dtype(t) for t in df.dtypes]]:
        text = df[c].map(lambda v: v if isinstance(v, str) else None)
        is_number = pd.to_numeric(text.str.replace(r"[₹$£€,\s]", "", regex=True), errors="coerce").notna()
        if is_number.any() and (is_number.sum() + df[c].map(lambda v: isinstance(v, (int, float)) and pd.notna(v)).sum()) >= 0.5 * df[c].notna().sum():
            found.append(("Numbers stored as text", f"'{c}' won't add up in Excel", is_number))
    return found


def check_spelling_variants(df):
    """'Delhi', 'delhi ' and 'DELHI' count as three groups in a pivot table."""
    found = []
    for c in df:
        text = df[c].map(lambda v: v if isinstance(v, str) else None).dropna()
        if text.empty or text.nunique() > 0.5 * len(text):  # skip free text and IDs
            continue
        key = text.str.lower().str.split().str.join(" ")
        usual = text.groupby(key).agg(lambda s: s.value_counts().index[0])
        odd = text != key.map(usual)
        if odd.any():
            names = ", ".join(sorted(repr(v) for v in text[odd].unique())[:4])
            found.append(("Inconsistent names", f"'{c}' has variants: {names}", odd.reindex(df.index, fill_value=False)))
    return found


def check_totals(df, price, qty, total, tolerance=0.01):
    """Does price x quantity equal the total? If not, is it off by a neat 10, 100 or 1000 times?"""
    p, q, t = (pd.to_numeric(df[c], errors="coerce") for c in (price, qty, total))
    expected = p * q
    usable = p.notna() & q.notna() & t.notna()

    def matches(value):
        return (t - value).abs() <= (tolerance * value.abs()).clip(lower=0.01)

    wrong, found = usable & ~matches(expected), []
    for factor in (10, 100, 1000, 0.1, 0.01, 0.001):
        hit = wrong & matches(expected * factor)
        if hit.any():
            share = 100 * t[hit].sum() / t[usable].sum()
            found.append(("Total is off by a fixed factor",
                          f"'{total}' is {factor:g} times price x quantity. These rows hold {share:.0f}% of the reported total", hit))
            wrong &= ~hit
    if wrong.any():
        found.append(("Total doesn't match", f"'{total}' is not price x quantity (discounts or tax may explain it)", wrong))
    return found


def run_checks(df, price=None, qty=None, total=None):
    found = check_duplicates(df) + check_missing(df) + check_numbers_as_text(df) + check_spelling_variants(df)
    return found + (check_totals(df, price, qty, total) if price and qty and total else [])


def write_report(df, found, path):
    summary = pd.DataFrame([{"Check": n, "What was found": d, "Rows": int(m.sum()), "% of rows": m.mean()} for n, d, m in found],
                           columns=["Check", "What was found", "Rows", "% of rows"])
    rows = [df[m].assign(**{"Problem": n + ": " + d, "Excel row": df.index[m] + 2}) for n, d, m in found]
    with pd.ExcelWriter(path, engine="openpyxl") as xl:
        summary.to_excel(xl, sheet_name="Summary", index=False)
        if rows:
            detail = pd.concat(rows)
            detail[["Problem", "Excel row", *df.columns]].to_excel(xl, sheet_name="Rows to check", index=False)
        for ws in xl.sheets.values():
            ws.freeze_panes = "A2"
            for col in ws.iter_cols(max_row=min(ws.max_row, 100)):
                ws.column_dimensions[col[0].column_letter].width = min(80, max(len(str(c.value or "")) for c in col) + 3)
                col[0].font, col[0].fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor="1F3A5F")
        for cell in xl.sheets["Summary"]["D"][1:]:
            cell.number_format = "0.0%"
    return summary


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("file")
    for name in ("price", "qty", "total"):
        ap.add_argument(f"--{name}", help=f"name of the {name} column")
    a = ap.parse_args()
    if any((a.price, a.qty, a.total)) and not all((a.price, a.qty, a.total)):
        ap.error("give --price, --qty and --total together")
    df = load(a.file)
    missing = [c for c in (a.price, a.qty, a.total) if c and c not in df.columns]
    if missing:
        ap.error(f"column not found: {missing}. The file has: {list(df.columns)}")
    out = Path(a.file).with_name(Path(a.file).stem + "_check.xlsx")
    summary = write_report(df, run_checks(df, a.price, a.qty, a.total), out)
    print(f"{len(df):,} rows checked.", summary.to_string(index=False) if len(summary) else "No problems found.", f"Report: {out}", sep="\n")


if __name__ == "__main__":
    main()
