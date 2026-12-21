"""Pull line items from FWD Insurance Indonesia monthly financial reports (konvensional).

The monthly report is a one-page PDF in the OJK publication format. Each line item
has two columns: same month last year and this month. pdftotext -layout keeps each
label and its two numbers on one line, so a label + two numbers regex is enough.
"""
import re
import subprocess
from pathlib import Path

import pandas as pd

RAW = Path("raw/fwd")
OUT = Path("output")

NUM = r"(\(?-?[\d.,]+\)?%?|-)"

# key, label as printed in the report
ITEMS = [
    ("premium", r"2\s+Pendapatan Premi"),
    ("reinsurance_premium", r"Premi Reasuransi"),
    ("net_premium", r"Jumlah Pendapatan Premi Neto"),
    ("investment_result", r"6\s+Hasil Investasi"),
    ("other_income", r"Pendapatan Lain"),
    ("total_income", r"9\s+Jumlah Pendapatan"),
    ("claims_paid", r"a\.\s*Klaim dan Manfaat Dibayar"),
    ("unit_redemption", r"b\.\s*Klaim Penebusan Unit"),
    ("reinsurance_claims", r"c\.\s*Klaim Reasuransi"),
    ("change_premium_reserve", r"d\.\s*Kenaikan \(Penurunan\) Cadangan Premi"),
    ("total_claims_benefits", r"Jumlah Beban Klaim dan Manfaat"),
    ("comm_first_year", r"Beban Komisi - Tahun Pertama"),
    ("comm_renewal", r"Beban Komisi - Tahun Lanjutan"),
    ("comm_overriding", r"Beban Komisi - Overriding"),
    ("acq_other", r"d\.\s*Beban Lainnya"),
    ("total_acquisition", r"Jumlah Beban Akuisisi"),
    ("marketing", r"a\s+Beban Pemasaran"),
    ("staff", r"- Beban Pegawai dan Pengurus"),
    ("opex_other_ga", r"- Lainnya"),
    ("opex_other", r"e\s+Beban Usaha Lainnya"),
    ("total_opex", r"Jumlah Beban Usaha"),
    ("asset_value_change", r"Kenaikan \(Penurunan\) Nilai Aset"),
    ("profit_before_tax", r"Laba \(Rugi\) Sebelum Pajak"),
    ("profit_after_tax", r"Laba \(Rugi\) Setelah Pajak"),
    ("equities", r"3\s+Saham"),
    ("corporate_bonds", r"4\s+Obligasi Korporasi"),
    ("gov_bonds", r"6\s+Surat Berharga yang Diterbitkan oleh Negara RI"),
    ("mutual_funds", r"10\s+Reksa Dana"),
    ("direct_investment", r"14\s+Penyertaan Langsung"),
    ("total_investment", r"Jumlah Investasi \(1 s/d 20\)"),
    ("total_assets", r"Jumlah Aset \(21 \+ 34\)"),
    ("premium_reserve", r"9\s+Cadangan Premi"),
    ("total_liabilities", r"Jumlah Liabilitas \(8 \+ 13\)"),
    ("paid_up_capital", r"16\s+Modal Disetor"),
    ("total_equity", r"Jumlah Ekuitas \(16 s/d 19\)"),
    ("admitted_assets", r"a\.\s*Aset Yang Diperkenankan"),
    ("solvency_level", r"c\.\s*Jumlah Tingkat Solvabilitas"),
    ("mmbr", r"f\.\s*Jumlah MMBR"),
    ("rbc", r"D\.\s*Rasio Pencapaian \(%\)(?: \*\))?"),
    ("investment_adequacy", r"a\.\s*Rasio Kecukupan Investasi \(%\)"),
    ("liquidity_ratio", r"b\.\s*Rasio Likuiditas \(%\)"),
]

MONTHS = {"Januari": 1, "Februari": 2, "Maret": 3, "April": 4, "Mei": 5, "Juni": 6,
          "Juli": 7, "Agustus": 8, "September": 9, "Oktober": 10, "November": 11,
          "Desember": 12}


def to_number(s):
    if s == "-":
        return 0.0
    neg = s.startswith("(")
    pct = s.endswith("%")
    s = s.strip("()%")
    if pct:
        v = float(s.replace(",", ".")) / 100
    else:
        # thousands separator is "." in most reports and "," in a few (e.g. September 2026)
        v = float(s.replace(".", "").replace(",", ""))
    return -v if neg else v


def read_report(path):
    text = subprocess.run(["pdftotext", "-layout", str(path), "-"],
                          capture_output=True, text=True).stdout
    # column headers look like "Desember 2024   Desember 2025"
    m = re.search(r"(\w+) (\d{4})\s+(\w+) (\d{4})", text[text.index("Laporan Posisi Keuangan"):])
    month = MONTHS[m.group(1)]
    y1, y2 = m.group(2), m.group(4)
    # the note under the statements says which year is audited
    plain = " ".join(subprocess.run(["pdftotext", str(path), "-"], capture_output=True, text=True).stdout.split())
    audited = re.findall(r"Tahun (\d{4}) berdasarkan SAK \(\s*Audited", plain)
    s1 = "audited" if y1 in audited else "unaudited"
    s2 = "audited" if y2 in audited else "unaudited"
    rows = []
    for key, label in ITEMS:
        hit = re.search(label + r"\s+" + NUM + r"\s+" + NUM, text)
        if not hit:
            print(f"  {path.name}: {key} not found")
            continue
        for year, val, status in [(y1, hit.group(1), s1), (y2, hit.group(2), s2)]:
            rows.append({"source": path.name, "year": int(year), "month": month,
                         "status": status,
                         "item": key, "value": to_number(val)})
    return rows


def main():
    rows = []
    for path in sorted(RAW.glob("monthly_*.pdf")):
        rows += read_report(path)
    df = pd.DataFrame(rows)
    # money items are in million Rp, ratios are fractions
    OUT.mkdir(exist_ok=True)
    df.to_csv(OUT / "fwd_monthly_items.csv", index=False)
    print(len(df), "rows from", df["source"].nunique(), "reports")
    return df


if __name__ == "__main__":
    main()
