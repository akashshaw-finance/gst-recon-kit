"""GSTR-2B vs Purchase Register reconciliation.

Matches every invoice in the purchase register (PR) against GSTR-2B, classifies each line,
and writes an Excel report with a summary, the full detail and a vendor follow-up list.
No row is ever dropped: input row counts and tax totals are checked against the output.

Usage:
    python gst_recon.py                                   # uses sample_data/
    python gst_recon.py --pr my_pr.xlsx --b2b my_2b.xlsx --out report.xlsx --tol 1
"""
import argparse
import re
from pathlib import Path

import pandas as pd

HERE = Path(__file__).parent
TAX = ["IGST", "CGST", "SGST"]

# Column aliases so the tool accepts common export layouts
ALIASES = {
    "gstin": ["gstin", "supplier gstin", "gstin of supplier", "vendor gstin"],
    "name": ["supplier name", "vendor name", "trade/legal name", "party name"],
    "inv": ["invoice no", "invoice number", "bill no", "document number"],
    "date": ["invoice date", "bill date", "document date"],
    "taxable": ["taxable value", "taxable amount"],
    "IGST": ["igst", "integrated tax"],
    "CGST": ["cgst", "central tax"],
    "SGST": ["sgst", "state/ut tax", "sgst/utgst"],
}


def standardise(df: pd.DataFrame, source: str) -> pd.DataFrame:
    lower = {c.strip().lower(): c for c in df.columns}
    out = pd.DataFrame(index=df.index)
    for key, names in ALIASES.items():
        col = next((lower[n] for n in names if n in lower), None)
        if col is None:
            raise ValueError(f"{source}: no column found for '{key}' (tried {names})")
        out[key] = df[col]
    out["gstin"] = out["gstin"].astype(str).str.strip().str.upper()
    out["date"] = pd.to_datetime(out["date"], errors="coerce")
    for c in ["taxable"] + TAX:
        out[c] = pd.to_numeric(out[c], errors="coerce").fillna(0.0)
    out["tax"] = out[TAX].sum(axis=1)
    out["key"] = out["inv"].map(norm_inv)
    out["row_id"] = [f"{source}-{i + 1}" for i in range(len(out))]
    return out


def norm_inv(x) -> str:
    """Normalise invoice numbers: case, separators, FY tags, leading zeros."""
    s = str(x).upper()
    s = re.sub(r"\b(?:20)?\d{2}\s*[-/]\s*(?:20)?\d{2}\b", "", s)   # drop FY tags like 26-27 / 2026-27
    s = re.sub(r"[^A-Z0-9]", "", s)
    s = re.sub(r"(?<=[A-Z])0+(?=\d)", "", s)
    return s


def reconcile(pr: pd.DataFrame, b2b: pd.DataFrame, tol: float) -> pd.DataFrame:
    m = pr.merge(b2b, on=["gstin", "key"], how="outer", suffixes=("_pr", "_2b"), indicator=True)

    def status(r):
        if r["_merge"] == "left_only":
            return "In PR, not in 2B"
        if r["_merge"] == "right_only":
            return "In 2B, not in PR"
        if abs(r["tax_pr"] - r["tax_2b"]) > tol or abs(r["taxable_pr"] - r["taxable_2b"]) > tol:
            return "Value mismatch"
        if pd.notna(r["date_pr"]) and pd.notna(r["date_2b"]) and r["date_pr"] != r["date_2b"]:
            return "Date mismatch"
        return "Matched" if r["inv_pr"] == r["inv_2b"] else "Matched (invoice no. format differs)"

    m["Status"] = m.apply(status, axis=1)
    m["Tax diff (PR - 2B)"] = (m["tax_pr"].fillna(0) - m["tax_2b"].fillna(0)).round(2)
    m["ITC at risk"] = m.apply(
        lambda r: r["tax_pr"] if r["Status"] == "In PR, not in 2B"
        else max(r["Tax diff (PR - 2B)"], 0) if r["Status"] == "Value mismatch" else 0.0, axis=1).round(2)
    return m


def check_integrity(pr, b2b, m):
    """Zero tolerance for silent data loss: every input row must appear exactly once."""
    pr_out = m["row_id_pr"].dropna()
    b2_out = m["row_id_2b"].dropna()
    assert pr_out.is_unique and set(pr_out) == set(pr["row_id"]), "PR rows lost or duplicated"
    assert b2_out.is_unique and set(b2_out) == set(b2b["row_id"]), "2B rows lost or duplicated"
    assert abs(m["tax_pr"].sum() - pr["tax"].sum()) < 0.01, "PR tax total changed"
    assert abs(m["tax_2b"].sum() - b2b["tax"].sum()) < 0.01, "2B tax total changed"


def write_report(m, pr, b2b, out: Path):
    detail = pd.DataFrame({
        "Status": m["Status"],
        "GSTIN": m["gstin"],
        "Vendor": m["name_pr"].fillna(m["name_2b"]),
        "Invoice (PR)": m["inv_pr"], "Invoice (2B)": m["inv_2b"],
        "Date (PR)": m["date_pr"].dt.date, "Date (2B)": m["date_2b"].dt.date,
        "Taxable (PR)": m["taxable_pr"], "Taxable (2B)": m["taxable_2b"],
        "Tax (PR)": m["tax_pr"], "Tax (2B)": m["tax_2b"],
        "Tax diff (PR - 2B)": m["Tax diff (PR - 2B)"], "ITC at risk": m["ITC at risk"],
        "PR row": m["row_id_pr"], "2B row": m["row_id_2b"],
    }).sort_values(["Status", "Vendor"])

    summary = (detail.groupby("Status")
               .agg(Lines=("Status", "size"), **{"Tax (PR)": ("Tax (PR)", "sum"), "Tax (2B)": ("Tax (2B)", "sum"),
                                                 "ITC at risk": ("ITC at risk", "sum")})
               .round(2).reset_index())
    summary.loc[len(summary)] = ["TOTAL", summary["Lines"].sum(), summary["Tax (PR)"].sum(),
                                 summary["Tax (2B)"].sum(), summary["ITC at risk"].sum()]
    controls = pd.DataFrame({
        "Check": ["PR rows in = rows out", "2B rows in = rows out", "PR tax in = out", "2B tax in = out"],
        "Input": [len(pr), len(b2b), round(pr["tax"].sum(), 2), round(b2b["tax"].sum(), 2)],
        "Output": [detail["PR row"].notna().sum(), detail["2B row"].notna().sum(),
                   round(detail["Tax (PR)"].sum(), 2), round(detail["Tax (2B)"].sum(), 2)],
    })
    controls["Result"] = ["OK" if a == b else "FAIL" for a, b in zip(controls["Input"], controls["Output"])]
    followup = (detail[detail["ITC at risk"] > 0]
                .groupby(["GSTIN", "Vendor"]).agg(Invoices=("Status", "size"), **{"ITC at risk": ("ITC at risk", "sum")})
                .round(2).sort_values("ITC at risk", ascending=False).reset_index())

    with pd.ExcelWriter(out, engine="xlsxwriter") as xw:
        wb = xw.book
        money = wb.add_format({"num_format": "#,##0.00"})
        head = wb.add_format({"bold": True, "bg_color": "#1F3A5F", "font_color": "white", "border": 1})
        for name, df in [("Summary", summary), ("Detail", detail), ("Vendor follow-up", followup), ("Controls", controls)]:
            df.to_excel(xw, sheet_name=name, index=False)
            ws = xw.sheets[name]
            for j, col in enumerate(df.columns):
                ws.write(0, j, col, head)
                width = max(12, min(40, int(df[col].astype(str).str.len().max() if len(df) else 10) + 2, len(col) + 2))
                ws.set_column(j, j, width, money if pd.api.types.is_float_dtype(df[col]) else None)
            ws.freeze_panes(1, 0)
            ws.autofilter(0, 0, len(df), len(df.columns) - 1)
    return summary, controls


def main():
    ap = argparse.ArgumentParser(description="GSTR-2B vs purchase register reconciliation")
    ap.add_argument("--pr", default=HERE / "sample_data" / "purchase_register.xlsx")
    ap.add_argument("--b2b", default=HERE / "sample_data" / "gstr2b.xlsx")
    ap.add_argument("--out", default=HERE / "output" / "gst_recon_report.xlsx")
    ap.add_argument("--tol", type=float, default=1.0, help="Rounding tolerance in rupees (default 1)")
    a = ap.parse_args()

    pr = standardise(pd.read_excel(a.pr), "PR")
    b2b = standardise(pd.read_excel(a.b2b), "2B")
    for df, src in [(pr, "PR"), (b2b, "2B")]:
        dup = df[df.duplicated(["gstin", "key"], keep=False)]
        if len(dup):
            raise SystemExit(f"{src}: {len(dup)} rows share the same GSTIN + invoice no. Fix duplicates first:\n{dup}")

    m = reconcile(pr, b2b, a.tol)
    check_integrity(pr, b2b, m)
    Path(a.out).parent.mkdir(parents=True, exist_ok=True)
    summary, controls = write_report(m, pr, b2b, Path(a.out))
    print(summary.to_string(index=False))
    print("\nControls:", "ALL OK" if (controls["Result"] == "OK").all() else "CHECK FAILED")
    print(f"Report -> {a.out}")


if __name__ == "__main__":
    main()
