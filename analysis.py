"""Compare FWD Insurance Indonesia (conventional) with the conventional life insurance industry.

Run fwd_extract.py and ojk_extract.py first. Writes the tables used by deck.py to output/.
"""
import pandas as pd

fwd = pd.read_csv("output/fwd_monthly_items.csv")
ojk = pd.read_csv("output/ojk_life_monthly.csv", parse_dates=["month"])
aaji = pd.read_csv("data/aaji_industry.csv")

# FWD: one value per item and period. Full years use the audited figure when the report has one.
MON = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
fwd["period"] = fwd.apply(lambda r: str(r.year) if r.month == 12 else f"Jan-{MON[r.month - 1]} {r.year}", axis=1)
fwd["rank"] = (fwd.status == "audited").astype(int)
best = fwd.sort_values("rank").drop_duplicates(["period", "item"], keep="last")
F = best.pivot(index="item", columns="period", values="value")
F = F[["2023", "2024", "2025", "Jan-Nov 2025", "Jan-Nov 2026"]]
status = best.drop_duplicates("period").set_index("period").status

# month by month: income statement items are year to date, so take the difference with the month before
FLOW = ["premium", "unit_redemption", "claims_paid", "investment_result", "total_acquisition", "total_opex", "profit_before_tax"]
ytd = best[best.item.isin(FLOW) & best.year.isin([2025, 2026])].pivot_table(index=["year", "month"], columns="item", values="value")
monthly = ytd.groupby(level="year").diff().fillna(ytd)
monthly.columns = [c + "_month" for c in monthly.columns]
series = ytd.join(monthly).reset_index()
fwd_checks = []
for c in ["premium", "unit_redemption", "claims_paid"]:
    for _, r in series[series[c + "_month"] < 0].iterrows():
        fwd_checks.append([int(r.year), int(r.month), c, "year to date total went down", round(r[c + "_month"] / 1e3, 1)])
fwd_checks = pd.DataFrame(fwd_checks, columns=["year", "month", "item", "issue", "change_bn"])

# industry: conventional life insurers from OJK
conv = ojk[ojk.segment == "Conventional"]


def ojk_value(account, month):
    s = conv[(conv.account.str.strip() == account) & (conv.month == month)].value_m
    return s.iloc[0] if len(s) else None


OJK_PERIODS = {"2023": "2023-12-01", "2024": "2024-12-01", "Jan-Jul 2024": "2024-07-01", "Jan-Jul 2025": "2025-07-01"}
OJK_ITEMS = {
    "premium": "Pendapatan premi",
    "investment_result": "Hasil Investasi",
    "claims_paid": "Klaim dan Manfaat Dibayar",
    "unit_redemption": "Klaim Penebusan Unit",
    "total_acquisition": "Jumlah Biaya Akuisisi",
    "total_opex": "Jumlah Beban Usaha",
    "profit_before_tax": "Laba (Rugi) Sebelum Pajak",
    "gov_bonds": "Surat Berharga yang Diterbitkan oleh Negara RI",
    "equities": "Saham",
    "mutual_funds": "Reksa Dana",
    "total_investment": "Jumlah Investasi",
    "total_assets": "JUMLAH ASET",
}
I = pd.DataFrame({p: {k: ojk_value(a, pd.Timestamp(m)) for k, a in OJK_ITEMS.items()} for p, m in OJK_PERIODS.items()})


def ratios(t):
    out = pd.DataFrame(index=t.columns)
    out["premium_bn"] = t.loc["premium"] / 1e3
    out["unit_redemption_pct"] = t.loc["unit_redemption"] / t.loc["premium"]
    out["claims_paid_pct"] = t.loc["claims_paid"] / t.loc["premium"]
    out["acquisition_pct"] = t.loc["total_acquisition"] / t.loc["premium"]
    out["opex_pct"] = t.loc["total_opex"] / t.loc["premium"]
    out["investment_result_bn"] = t.loc["investment_result"] / 1e3
    out["profit_before_tax_bn"] = t.loc["profit_before_tax"] / 1e3
    out["gov_bonds_share"] = t.loc["gov_bonds"] / t.loc["total_investment"]
    out["equities_share"] = t.loc["equities"] / t.loc["total_investment"]
    out["mutual_funds_share"] = t.loc["mutual_funds"] / t.loc["total_investment"]
    out["total_assets_bn"] = t.loc["total_assets"] / 1e3
    return out


fwd_r = ratios(F)
fwd_r["status"] = status
fwd_r["rbc"] = F.loc["rbc"]
fwd_r["paid_up_capital_bn"] = F.loc["paid_up_capital"] / 1e3
ind_r = ratios(I)

# premium growth and market share (FWD premium over conventional industry premium)
growth = {
    "2024": F.at["premium", "2024"] / F.at["premium", "2023"] - 1,
    "2025": F.at["premium", "2025"] / F.at["premium", "2024"] - 1,
    "Jan-Nov 2026": F.at["premium", "Jan-Nov 2026"] / F.at["premium", "Jan-Nov 2025"] - 1,
}
a = aaji.set_index(["period", "metric"]).value_tn
ind_growth = {
    "2024": I.at["premium", "2024"] / I.at["premium", "2023"] - 1,           # OJK
    "2025": aaji.query("period == '2025' and metric == 'conventional_premium'").growth_yoy.iloc[0],  # AAJI
    "Jan-Nov 2026": aaji.query("period == '9M 2026' and metric == 'total_premium'").growth_yoy.iloc[0],  # AAJI, Jan-Sep
}
share = {
    "2023": F.at["premium", "2023"] / I.at["premium", "2023"],
    "2024": F.at["premium", "2024"] / I.at["premium", "2024"],
    "2025": F.at["premium", "2025"] / (a["2025", "conventional_premium"] * 1e6),
}
market = pd.DataFrame({"fwd_growth": growth, "industry_growth": ind_growth, "fwd_share": share}).loc[["2023", "2024", "2025", "Jan-Nov 2026"]]
market["industry_source"] = {"2023": "OJK", "2024": "OJK", "2025": "AAJI, conventional", "Jan-Nov 2026": "AAJI, all life insurers, Jan-Sep"}.values()

# profit bridge Jan-Nov 2025 -> Jan-Nov 2026
# profit before tax = total income - total expenses - asset value change (line 19 is subtracted in the report)
p0, p1 = "Jan-Nov 2025", "Jan-Nov 2026"
d = F[p1] - F[p0]
bridge = pd.Series({
    "Profit Jan-Nov 2025": F.at["profit_before_tax", p0],
    "Net premium": d["net_premium"],
    "Unit redemptions": -d["unit_redemption"],
    "Other claims and reserves": -(d["total_claims_benefits"] - d["unit_redemption"]),
    "Acquisition costs": -d["total_acquisition"],
    "Operating costs": -d["total_opex"],
    "Investment result": d["investment_result"],
    "Other income": d["other_income"],
    "Asset value change": -d["asset_value_change"],
}) / 1e3
bridge["Profit Jan-Nov 2026"] = F.at["profit_before_tax", p1] / 1e3
assert abs(bridge.iloc[:-1].sum() - bridge.iloc[-1]) < 0.5, "bridge does not add up"

# redemptions against the size of the unit-link book: Jan-Nov redemptions / premium reserve at the end of the year before
reserve = lambda y: best[(best.item == "premium_reserve") & (best.year == y) & (best.month == 12)].value.iloc[0]
red_reserve = pd.Series({
    "Jan-Nov 2025": F.at["unit_redemption", "Jan-Nov 2025"] / reserve(2024),
    "Jan-Nov 2026": F.at["unit_redemption", "Jan-Nov 2026"] / reserve(2025),
}, name="redemption_to_reserve")

# audited vs unaudited 2024: how much did the year-end numbers move after audit
raw24 = fwd[(fwd.year == 2024) & (fwd.month == 12)].pivot(index="item", columns="status", values="value")
raw24["change"] = raw24.audited - raw24.unaudited
audit = raw24[raw24.change.abs() > 0.01 * raw24.unaudited.abs().clip(lower=1)].copy()
audit = audit[~audit.index.isin(["rbc", "liquidity_ratio", "investment_adequacy"]) | (audit.change.abs() > 0.005)]

fwd_r.round(4).T.to_csv("output/fwd_summary.csv")
ind_r.round(4).T.to_csv("output/industry_summary.csv")
market.round(4).to_csv("output/market.csv")
bridge.to_csv("output/profit_bridge.csv", header=["rp_bn"])
audit.to_csv("output/fwd_audit_changes.csv")
series.to_csv("output/fwd_monthly_series.csv", index=False)
fwd_checks.to_csv("output/fwd_checks.csv", index=False)
red_reserve.round(4).to_csv("output/redemption_reserve.csv")

if __name__ == "__main__":
    pd.set_option("display.width", 200)
    print(fwd_r.T.round(3).to_string(), "\n")
    print(ind_r.T.round(3).to_string(), "\n")
    print(market.round(3).to_string(), "\n")
    print(bridge.round(1).to_string(), "\n")
    print(audit.to_string(), "\n")
    print((series.set_index(["year", "month"])[[c + "_month" for c in FLOW]] / 1e3).round(0).to_string(), "\n")
    print(fwd_checks.to_string(), "\n")
    print(red_reserve.round(3).to_string())
