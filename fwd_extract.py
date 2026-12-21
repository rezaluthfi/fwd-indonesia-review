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
    ("reinsurance_premium", r"3\s+Premi Reasuransi"),  # not "Tagihan Premi Reasuransi" on the balance sheet
    ("unearned_premium_change", r"Penurunan \(Kenaikan\) Cadangan Atas Premi Yang Belum Merupakan Pendapatan"),
    ("net_premium", r"Jumlah Pendapatan Premi Neto"),
    ("investment_result", r"6\s+Hasil Investasi"),
    ("other_income", r"Pendapatan Lain"),
    ("total_income", r"9\s+Jumlah Pendapatan"),
    ("claims_paid", r"a\.\s*Klaim dan Manfaat Dibayar"),
    ("unit_redemption", r"b\.\s*Klaim Penebusan Unit"),
    ("reinsurance_claims", r"c\.\s*Klaim Reasuransi"),
    ("change_premium_reserve", r"d\.\s*Kenaikan \(Penurunan\) Cadangan Premi"),
    ("change_claim_reserve", r"e\.\s*Kenaikan \(Penurunan\) Cadangan Klaim"),
    ("change_catastrophic_reserve", r"f\.\s*Kenaikan \(Penurunan\) Cadangan atas Risiko Bencana \(Catastrophic\)"),
    ("total_claims_benefits", r"Jumlah Beban Klaim dan Manfaat"),
    ("comm_first_year", r"Beban Komisi - Tahun Pertama"),
    ("comm_renewal", r"Beban Komisi - Tahun Lanjutan"),
    ("comm_overriding", r"Beban Komisi - Overriding"),
    ("acq_other", r"d\.\s*Beban Lainnya"),
    ("total_acquisition", r"Jumlah Beban Akuisisi"),
    ("total_insurance_expense", r"Jumlah Beban Asuransi"),
    ("marketing", r"a\s+Beban Pemasaran"),
    ("staff", r"- Beban Pegawai dan Pengurus"),
    ("training", r"- Beban Pendidikan dan Pelatihan"),
    ("opex_other_ga", r"- Lainnya"),
    ("management_fee", r"c\s+Beban Manajemen"),
    ("mortality", r"d\s+Beban Mortalitas"),
    ("opex_other", r"e\s+Beban Usaha Lainnya"),
    ("total_opex", r"Jumlah Beban Usaha"),
    ("total_expenses", r"18\s+Jumlah Beban"),
    ("asset_value_change", r"Kenaikan \(Penurunan\) Nilai Aset"),
    ("profit_before_tax", r"Laba \(Rugi\) Sebelum Pajak"),
    ("profit_after_tax", r"Laba \(Rugi\) Setelah Pajak"),
    ("oci", r"23\s+Pendapatan Komprehensif Lain"),
    ("total_comprehensive", r"24\s+Total Laba \(Rugi\) Komprehensif"),
    ("equities", r"3\s+Saham"),
    ("corporate_bonds", r"4\s+Obligasi Korporasi"),
    ("gov_bonds", r"6\s+Surat Berharga yang Diterbitkan oleh Negara RI"),
    ("mutual_funds", r"10\s+Reksa Dana"),
    ("direct_investment", r"14\s+Penyertaan Langsung"),
    ("deposits", r"1\s+Deposito Berjangka"),
    ("certificates_of_deposit", r"2\s+Sertifikat Deposito"),
    ("mtn", r"5\s+MTN"),
    ("foreign_gov_bonds", r"7\s+Surat Berharga yang Diterbitkan oleh Negara Selain Negara RI"),
    ("bi_securities", r"8\s+Surat Berharga yang Diterbitkan oleh Bank Indonesia"),
    ("multilateral_securities", r"9\s+Surat Berharga yang Diterbitkan oleh Lembaga Multinasional"),
    ("abs", r"11\s+Efek Beragun Aset"),
    ("reit", r"12\s+Dana Investasi Real Estat"),
    ("repo", r"13\s+REPO"),
    ("property_investment", r"15\s+Tanah, Bangunan dengan Hak Strata, atau Tanah dengan Bangunan untuk Investasi"),
    ("executing_financing", r"16\s+Pembiayaan Melalui Kerjasama dengan Pihak Lain \(Executing\)"),
    ("gold", r"17\s+Emas Murni"),
    ("mortgage_loans", r"18\s+Pinjaman yang Dijamin dengan Hak Tanggungan"),
    ("policy_loans", r"19\s+Pinjaman Polis"),
    ("other_investment", r"20\s+Investasi Lain"),
    ("total_investment", r"Jumlah Investasi \(1 s/d 20\)"),
    ("total_assets", r"Jumlah Aset \(21 \+ 34\)"),
    ("total_debt", r"8\s+Jumlah Utang \(1 s/d 7\)"),
    ("premium_reserve", r"9\s+Cadangan Premi"),
    ("unearned_premium_reserve", r"10\s+Cadangan Atas Premi Yang Belum Merupakan Pendapatan"),
    ("claim_reserve", r"11\s+Cadangan Klaim"),
    ("catastrophic_reserve", r"12\s+Cadangan atas Risiko Bencana \(Catastrophic\)"),
    ("technical_reserves", r"13\s+Jumlah Cadangan Teknis \(9 s/d 12\)"),
    ("total_liabilities", r"Jumlah Liabilitas \(8 \+ 13\)"),
    ("paid_up_capital", r"16\s+Modal Disetor"),
    ("share_premium", r"17\s+Agio Saham"),
    ("retained_earnings", r"18\s+Saldo Laba"),
    ("other_equity", r"19\s+Komponen Ekuitas Lainnya"),
    ("total_equity", r"Jumlah Ekuitas \(16 s/d 19\)"),
    ("admitted_assets", r"a\.\s*Aset Yang Diperkenankan"),
    ("solvency_liabilities", r"b\.\s*Kewajiban"),
    ("solvency_level", r"c\.\s*Jumlah Tingkat Solvabilitas"),
    ("credit_risk", r"a\.\s*Risiko Kredit"),
    ("liquidity_risk", r"b\.\s*Risiko Likuditas"),
    ("market_risk", r"c\.\s*Risiko Pasar"),
    ("insurance_risk", r"d\.\s*Risiko Asuransi"),
    ("operational_risk", r"e\.\s*Risiko Operasional"),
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
        hits = list(re.finditer(label + r"\s+" + NUM + r"\s+" + NUM, text))
        if not hits:
            raise ValueError(f"{path.name}: '{key}' not found. Check that pdftotext is the poppler version.")
        if len(hits) > 1:
            raise ValueError(f"{path.name}: '{key}' matches {len(hits)} lines. Make the label pattern more specific.")
        hit = hits[0]
        for year, val, status in [(y1, hit.group(1), s1), (y2, hit.group(2), s2)]:
            rows.append({"source": path.name, "year": int(year), "month": month,
                         "status": status,
                         "item": key, "value": to_number(val)})
    return rows


# accounting identities every report must satisfy (million Rp, rounding allowed)
CHECKS = [
    ("net premium", "net_premium", ["premium", "reinsurance_premium", "unearned_premium_change"], []),
    ("total income", "total_income", ["net_premium", "investment_result", "other_income"], []),
    ("claims and benefits", "total_claims_benefits", ["claims_paid", "unit_redemption", "reinsurance_claims", "change_premium_reserve",
                                                      "change_claim_reserve", "change_catastrophic_reserve"], []),
    ("acquisition", "total_acquisition", ["comm_first_year", "comm_renewal", "comm_overriding", "acq_other"], []),
    ("insurance expense", "total_insurance_expense", ["total_claims_benefits", "total_acquisition"], []),
    ("operating expenses", "total_opex", ["marketing", "staff", "training", "opex_other_ga", "management_fee", "mortality", "opex_other"], []),
    ("investments", "total_investment", ["deposits", "certificates_of_deposit", "equities", "corporate_bonds", "mtn", "gov_bonds",
                                         "foreign_gov_bonds", "bi_securities", "multilateral_securities", "mutual_funds", "abs", "reit",
                                         "repo", "direct_investment", "property_investment", "executing_financing", "gold",
                                         "mortgage_loans", "policy_loans", "other_investment"], []),
    ("total expenses", "total_expenses", ["total_insurance_expense", "total_opex"], []),
    ("profit before tax", "profit_before_tax", ["total_income"], ["total_expenses", "asset_value_change"]),
    ("comprehensive income", "total_comprehensive", ["profit_after_tax", "oci"], []),
    ("technical reserves", "technical_reserves", ["premium_reserve", "unearned_premium_reserve", "claim_reserve", "catastrophic_reserve"], []),
    ("liabilities", "total_liabilities", ["total_debt", "technical_reserves"], []),
    ("equity", "total_equity", ["paid_up_capital", "share_premium", "retained_earnings", "other_equity"], []),
    ("balance sheet", "total_assets", ["total_liabilities", "total_equity"], []),
    ("solvency", "solvency_level", ["admitted_assets"], ["solvency_liabilities"]),
    ("risk-based capital", "mmbr", ["credit_risk", "liquidity_risk", "market_risk", "insurance_risk", "operational_risk"], []),
]


def check(df):
    problems = []
    for (src, year), g in df.groupby(["source", "year"]):
        v = g.set_index("item").value
        for name, total, plus, minus in CHECKS:
            diff = v[total] - (sum(v[k] for k in plus) - sum(v[k] for k in minus))
            if abs(diff) > 3:
                problems.append(f"{src} {year}: {name} off by {diff:,.0f}")
        rbc = v["solvency_level"] / v["mmbr"]
        if abs(rbc - v["rbc"]) > 0.01:
            problems.append(f"{src} {year}: RBC {v['rbc']:.2f} vs solvency / MMBR {rbc:.2f}")
    if problems:
        raise ValueError("extraction failed checks:\n" + "\n".join(problems))


def main():
    rows = []
    for path in sorted(RAW.glob("monthly_*.pdf")):
        rows += read_report(path)
    df = pd.DataFrame(rows)
    assert (df.groupby("source").size() == 2 * len(ITEMS)).all(), "every report should give two values per item"
    check(df)
    # money items are in million Rp, ratios are fractions
    OUT.mkdir(exist_ok=True)
    df.to_csv(OUT / "fwd_monthly_items.csv", index=False)
    print(len(df), "rows from", df["source"].nunique(), "reports, all checks passed")
    return df


if __name__ == "__main__":
    main()
