"""Generate dummy GSTR-2B and purchase register files with planted discrepancies.

All vendors, GSTINs and invoices are fictitious.
Run:  python make_sample_data.py
"""
import random
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

random.seed(42)
OUT = Path(__file__).parent / "sample_data"
OUT.mkdir(exist_ok=True)

VENDORS = ["Apex Pharma Traders", "Bluewave Distributors", "Crescent Medisupply", "Delta Healthcare",
           "Evergreen Chemists", "Fortune Lifesciences", "Galaxy Surgicals", "Horizon Drug House",
           "Indus Medicorp", "Jupiter Pharma Agencies", "Kaveri Enterprises", "Lotus Wellness"]
STATES = ["27", "27", "27", "24", "29", "19", "07"]  # mostly Maharashtra
HOME_STATE = "27"


def fake_gstin(i):
    pan = "".join(random.choices("BCDGHJKLMNPRSTVWXZ", k=5)) + f"{1000 + i * 37 % 9000:04d}" + random.choice("ABCDEFGH")
    return f"{random.choice(STATES)}{pan}1Z{random.choice('0123456789')}"


vendors = [(name, fake_gstin(i)) for i, name in enumerate(VENDORS)]
rows = []
start = date(2026, 4, 1)
for n in range(120):
    name, gstin = random.choice(vendors)
    taxable = round(random.uniform(5_000, 250_000), 2)
    rate = random.choice([5, 12, 18])
    tax = round(taxable * rate / 100, 2)
    inter = gstin[:2] != HOME_STATE
    rows.append({
        "Supplier GSTIN": gstin, "Supplier Name": name,
        "Invoice No": f"{name[:3].upper()}/26-27/{random.randint(100, 9999)}",
        "Invoice Date": start + timedelta(days=random.randint(0, 29)),
        "Taxable Value": taxable,
        "IGST": tax if inter else 0.0,
        "CGST": 0.0 if inter else round(tax / 2, 2),
        "SGST": 0.0 if inter else round(tax / 2, 2),
    })
base = pd.DataFrame(rows).drop_duplicates(subset=["Supplier GSTIN", "Invoice No"]).reset_index(drop=True)

pr = base.copy()
gstr2b = base.copy()

# Planted discrepancies -------------------------------------------------------
idx = list(gstr2b.index)
random.shuffle(idx)
missing_in_2b = idx[:8]            # vendor hasn't filed GSTR-1
value_diff = idx[8:14]             # tax value differs
date_diff = idx[14:18]             # invoice date differs
format_diff = idx[18:26]           # same invoice, different number format

for i in value_diff:
    gstr2b.loc[i, "Taxable Value"] = round(gstr2b.loc[i, "Taxable Value"] * random.choice([0.9, 1.1]), 2)
    for c in ["IGST", "CGST", "SGST"]:
        gstr2b.loc[i, c] = round(gstr2b.loc[i, c] * random.choice([0.9, 1.1]), 2)
for i in date_diff:
    gstr2b.loc[i, "Invoice Date"] = gstr2b.loc[i, "Invoice Date"] + timedelta(days=random.randint(3, 20))
for i in format_diff:
    inv = gstr2b.loc[i, "Invoice No"]
    gstr2b.loc[i, "Invoice No"] = random.choice([inv.replace("/", "-"), inv.replace("/26-27/", "/"), inv.lower()])
gstr2b = gstr2b.drop(index=missing_in_2b)

# Invoices in 2B but not booked in PR
extra = base.sample(5, random_state=1).copy()
extra["Invoice No"] = [f"NEW/26-27/{random.randint(10000, 99999)}" for _ in range(len(extra))]
gstr2b = pd.concat([gstr2b, extra], ignore_index=True)

# Rounding-only differences (should still match within tolerance)
for i in random.sample(list(pr.index), 6):
    pr.loc[i, "CGST"] = round(pr.loc[i, "CGST"] + 0.4, 2) if pr.loc[i, "CGST"] else pr.loc[i, "CGST"]

pr = pr.rename(columns={"Supplier GSTIN": "GSTIN", "Supplier Name": "Vendor Name", "Invoice No": "Bill No",
                        "Invoice Date": "Bill Date"})
pr.insert(0, "Voucher No", [f"PV{1000 + k}" for k in range(len(pr))])

pr.to_excel(OUT / "purchase_register.xlsx", index=False)
gstr2b.to_excel(OUT / "gstr2b.xlsx", index=False)
print(f"Purchase register: {len(pr)} rows | GSTR-2B: {len(gstr2b)} rows -> {OUT}")
