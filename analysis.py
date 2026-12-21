"""Compare FWD Insurance Indonesia (conventional) with the conventional life insurance industry.

Run fwd_extract.py and ojk_extract.py first. Writes the tables used by deck.py to output/.
OJK stopped the Excel statistics after July 2025 and moved them to its Portal Data (data.ojk.go.id/SJKPublic).
Later industry periods come from data/ojk_portal_life.csv, taken from that portal.
"""
import pandas as pd

fwd = pd.read_csv("output/fwd_monthly_items.csv")
ojk = pd.read_csv("output/ojk_life_monthly.csv", parse_dates=["month"])
portal = pd.read_csv("data/ojk_portal_life.csv")

# FWD: one value per item and period. Full years use the audited figure when the report has one.
MON = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
fwd["period"] = fwd.apply(lambda r: str(r.year) if r.month == 12 else f"Jan-{MON[r.month - 1]} {r.year}", axis=1)
fwd["rank"] = (fwd.status == "audited").astype(int)
best = fwd.sort_values("rank").drop_duplicates(["period", "item"], keep="last")
F = best.pivot(index="item", columns="period", values="value")
F = F[["2023", "2024", "2025", "Jan-Nov 2025", "Jan-Nov 2026"]]
status = best.drop_duplicates("period").set_index("period").status

# month by month: income statement items are year to date, so take the difference with the month before
FLOW = ["premium", "net_premium", "unit_redemption", "claims_paid", "reinsurance_claims", "change_premium_reserve", "investment_result",
        "other_income", "asset_value_change", "total_acquisition", "total_opex", "profit_before_tax", "oci", "total_comprehensive"]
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
    "direct_investment": "Penyertaan Langsung",
    "total_investment": "Jumlah Investasi",
    "total_assets": "JUMLAH ASET",
    "oci": "Pendapatan Komprehensif Lain",
    "total_comprehensive": "Total Laba (Rugi) Komprehensif",
}
I = pd.DataFrame({p: {k: ojk_value(a, pd.Timestamp(m)) for k, a in OJK_ITEMS.items()} for p, m in OJK_PERIODS.items()})


def portal_value(account, month):
    s = portal[(portal.account == account) & (portal.month == month)].value_m
    return s.iloc[0] if len(s) else None


def portal_period(month):
    v = {k: portal_value(a, month) for k, a in OJK_ITEMS.items()}
    inv = portal[(portal.dataset == "Rincian Investasi") & (portal.month == month)].value_m
    v["total_investment"] = inv.sum() if len(inv) else None
    return v


# 2023 also comes from the portal: OJK revised Dec 2023 after the Excel file was published (premium about 1% higher)
PORTAL_PERIODS = {"2023": "2023-12", "2025": "2025-12", "Jan-Oct 2025": "2025-10", "Jan-Oct 2026": "2026-10"}
for p, m in PORTAL_PERIODS.items():
    # the portal file holds only the income statement for Dec 2023; keep the Excel balance sheet items for that year
    I[p] = pd.Series(portal_period(m)).combine_first(I[p]) if p in I else pd.Series(portal_period(m))

# the portal and the Excel files should agree where they overlap
portal_check = []
for m in ["2024-12", "2025-07"]:
    for k in ["premium", "unit_redemption", "total_acquisition", "total_opex", "gov_bonds", "total_investment"]:
        xl = ojk_value(OJK_ITEMS[k], pd.Timestamp(m + "-01"))
        pt = portal_period(m)[k]
        portal_check.append([m, k, xl, pt, pt - xl])
portal_check = pd.DataFrame(portal_check, columns=["month", "item", "excel_m", "portal_m", "diff_m"])
assert portal_check.diff_m.abs().max() < 1, "portal and Excel files disagree"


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
    out["direct_investment_share"] = t.loc["direct_investment"] / t.loc["total_investment"]
    out["acq_opex_bn"] = (t.loc["total_acquisition"] + t.loc["total_opex"]) / 1e3
    out["total_assets_bn"] = t.loc["total_assets"] / 1e3
    return out


fwd_r = ratios(F)
fwd_r["status"] = status
fwd_r["rbc"] = F.loc["rbc"]
fwd_r["paid_up_capital_bn"] = F.loc["paid_up_capital"] / 1e3
fwd_r["oci_bn"] = F.loc["oci"] / 1e3
fwd_r["total_comprehensive_bn"] = F.loc["total_comprehensive"] / 1e3
fwd_r["total_equity_bn"] = F.loc["total_equity"] / 1e3
fwd_r["market_risk_bn"] = F.loc["market_risk"] / 1e3
fwd_r["direct_investment_bn"] = F.loc["direct_investment"] / 1e3
ind_r = ratios(I)

# premium growth and market share (FWD premium over conventional industry premium)
# FWD Jan-Oct, to compare with the latest industry month on the OJK portal
FO = best[best.period.isin(["Jan-Oct 2025", "Jan-Oct 2026"])].pivot(index="item", columns="period", values="value")
growth = {
    "2024": F.at["premium", "2024"] / F.at["premium", "2023"] - 1,
    "2025": F.at["premium", "2025"] / F.at["premium", "2024"] - 1,
    "Jan-Oct 2026": FO.at["premium", "Jan-Oct 2026"] / FO.at["premium", "Jan-Oct 2025"] - 1,
}
ind_growth = {
    "2024": I.at["premium", "2024"] / I.at["premium", "2023"] - 1,
    "2025": I.at["premium", "2025"] / I.at["premium", "2024"] - 1,
    "Jan-Oct 2026": I.at["premium", "Jan-Oct 2026"] / I.at["premium", "Jan-Oct 2025"] - 1,
}
share = {
    "2023": F.at["premium", "2023"] / I.at["premium", "2023"],
    "2024": F.at["premium", "2024"] / I.at["premium", "2024"],
    "2025": F.at["premium", "2025"] / I.at["premium", "2025"],
    "Jan-Oct 2026": FO.at["premium", "Jan-Oct 2026"] / I.at["premium", "Jan-Oct 2026"],
}
market = pd.DataFrame({"fwd_growth": growth, "industry_growth": ind_growth, "fwd_share": share}).loc[["2023", "2024", "2025", "Jan-Oct 2026"]]
market["industry_source"] = ["OJK Portal Data", "OJK Excel (2024) and Portal Data (2023)", "OJK Portal Data", "OJK Portal Data"]

# profit bridge Jan-Nov 2025 -> Jan-Nov 2026
# profit before tax = total income - total expenses - asset value change (line 19 is subtracted in the report)
# Unit redemptions, investment result and asset value change are shown as one item. Most unit-link money belongs to
# policyholders: when they redeem, or when fund values fall, the fund and its reserve fall too, so these three lines
# largely offset each other and are not separate profit drivers.
p0, p1 = "Jan-Nov 2025", "Jan-Nov 2026"
d = F[p1] - F[p0]
bridge = pd.Series({
    "Profit Jan-Nov 2025": F.at["profit_before_tax", p0],
    "Net premium": d["net_premium"],
    "Unit-link items, net": d["investment_result"] - d["unit_redemption"] - d["asset_value_change"],
    "Claims paid, reinsurance and reserves": -(d["total_claims_benefits"] - d["unit_redemption"]),
    "Acquisition costs": -d["total_acquisition"],
    "Operating costs": -d["total_opex"],
    "Other income": d["other_income"],
}) / 1e3
bridge["Profit Jan-Nov 2026"] = F.at["profit_before_tax", p1] / 1e3
assert abs(bridge.iloc[:-1].sum() - bridge.iloc[-1]) < 0.5, "bridge does not add up"
unit_link_parts = pd.Series({"Unit redemptions": -d["unit_redemption"], "Investment result": d["investment_result"],
                             "Asset value change": -d["asset_value_change"]}) / 1e3

# check the offset: monthly change in the premium reserve on the balance sheet should be close to
# the reserve charge in the income statement plus the asset value change
m26 = series[series.year == 2026].set_index("month")
res = best[(best.item == "premium_reserve") & (best.year.isin([2025, 2026]))].set_index(["year", "month"]).value.sort_index().diff()
offset = pd.DataFrame({"balance_sheet_change": res.loc[2026],
                       "reserve_charge_plus_asset_value_change": m26.change_premium_reserve_month + m26.asset_value_change_month}) / 1e3
s26 = series[series.year == 2026]
offset_corr = s26.investment_result_month.corr(s26.asset_value_change_month)

# equity roll-forward: each month, the change in equity should equal total comprehensive income
eq = best[(best.item == "total_equity") & (best.year.isin([2025, 2026]))].set_index(["year", "month"]).value.sort_index()
equity_check = pd.DataFrame({"equity_change": eq.diff(),
                             "comprehensive_income": series.set_index(["year", "month"]).total_comprehensive_month})
equity_check["gap"] = equity_check.equity_change - equity_check.comprehensive_income
equity_check = equity_check.loc[2026] / 1e3
assert equity_check.gap.drop(11).abs().max() < 0.01, "equity roll-forward breaks before November 2026"
re_ = best[(best.item == "retained_earnings") & (best.year.isin([2025, 2026]))].set_index(["year", "month"]).value
rbc = best[(best.item == "rbc") & (best.year.isin([2025, 2026]))].set_index(["year", "month"]).value

# facts quoted in the brief
mm = lambda c, months, y=2026: series[(series.year == y) & series.month.isin(months)][c + "_month"].sum()
pbt26 = series[series.year == 2026].set_index("month").profit_before_tax_month
rc26 = series[series.year == 2026].set_index("month").change_premium_reserve_month
added = rc26.drop(5)[rc26.drop(5) > 0]
facts = pd.Series({
    "growth_jan_aug": mm("premium", range(1, 9)) / mm("premium", range(1, 9), 2025) - 1,
    "growth_sep_nov": mm("premium", range(9, 12)) / mm("premium", range(9, 12), 2025) - 1,
    "acq_ratio_jan_aug": mm("total_acquisition", range(1, 9)) / mm("premium", range(1, 9)),
    "acq_ratio_sep_nov": mm("total_acquisition", range(9, 12)) / mm("premium", range(9, 12)),
    "acq_ratio_oct": mm("total_acquisition", [10]) / mm("premium", [10]),
    "may_profit_bn": pbt26[5] / 1e3,
    "may_profit_share": pbt26[5] / pbt26.sum(),
    "may_reserve_charge_bn": rc26[5] / 1e3,
    "reserve_added_other_months": len(added),
    "reserve_added_min_bn": added.min() / 1e3,
    "reserve_added_max_bn": added.max() / 1e3,
    "offset_corr": offset_corr,
    "offset_max_gap_bn": (offset.balance_sheet_change - offset.reserve_charge_plus_asset_value_change).abs().max(),
    "fwd_redemption_change_jan_oct": FO.at["unit_redemption", "Jan-Oct 2026"] / FO.at["unit_redemption", "Jan-Oct 2025"] - 1,
    "industry_redemption_change_jan_oct": I.at["unit_redemption", "Jan-Oct 2026"] / I.at["unit_redemption", "Jan-Oct 2025"] - 1,
    "fwd_redemption_pct_jan_oct_2026": FO.at["unit_redemption", "Jan-Oct 2026"] / FO.at["premium", "Jan-Oct 2026"],
    "fwd_cost_pct_jan_oct_2026": (FO.at["total_acquisition", "Jan-Oct 2026"] + FO.at["total_opex", "Jan-Oct 2026"]) / FO.at["premium", "Jan-Oct 2026"],
    # November 2026: equity rose more than comprehensive income, and the difference sits in retained earnings
    "nov_equity_gap_bn": equity_check.at[11, "gap"],
    "nov_retained_earnings_gap_bn": ((re_[2026, 11] - re_[2025, 12]) - F.at["profit_after_tax", p1]) / 1e3,
    "equity_without_nov_gap_bn": F.at["total_equity", p1] / 1e3 - equity_check.at[11, "gap"],
    "rbc_oct_2025": rbc[2025, 10], "rbc_nov_2025": rbc[2025, 11], "rbc_apr_2026": rbc[2026, 4],
    "rbc_may_2026": rbc[2026, 5], "rbc_oct_2026": rbc[2026, 10], "rbc_nov_2026": rbc[2026, 11],
    "industry_oci_jan_oct_2025_tn": I.at["oci", "Jan-Oct 2025"] / 1e6,
    "industry_oci_jan_oct_2026_tn": I.at["oci", "Jan-Oct 2026"] / 1e6,
    "industry_pbt_jan_oct_2025_tn": I.at["profit_before_tax", "Jan-Oct 2025"] / 1e6,
    "industry_pbt_jan_oct_2026_tn": I.at["profit_before_tax", "Jan-Oct 2026"] / 1e6,
    "industry_tci_jan_oct_2025_tn": I.at["total_comprehensive", "Jan-Oct 2025"] / 1e6,
    "industry_tci_jan_oct_2026_tn": I.at["total_comprehensive", "Jan-Oct 2026"] / 1e6,
    "other_income_jan_nov_2025_bn": F.at["other_income", p0] / 1e3,
    "other_income_jan_nov_2026_bn": F.at["other_income", p1] / 1e3,
})
assert abs(pbt26.sum() / 1e3 - F.at["profit_before_tax", p1] / 1e3) < 0.5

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
unit_link_parts.round(1).to_csv("output/unit_link_parts.csv", header=["rp_bn"])
offset.round(1).to_csv("output/unit_link_offset_check.csv")
facts.round(4).to_csv("output/facts.csv", header=["value"])
portal_check.round(3).to_csv("output/ojk_portal_check.csv", index=False)
equity_check.round(1).to_csv("output/fwd_equity_check.csv")

if __name__ == "__main__":
    pd.set_option("display.width", 200)
    print(fwd_r.T.round(3).to_string(), "\n")
    print(ind_r.T.round(3).to_string(), "\n")
    print(portal_check.round(3).to_string(), "\n")
    print(market.round(3).to_string(), "\n")
    print(bridge.round(1).to_string(), "\n")
    print(audit.to_string(), "\n")
    print((series.set_index(["year", "month"])[[c + "_month" for c in FLOW]] / 1e3).round(0).to_string(), "\n")
    print(fwd_checks.to_string(), "\n")
    print(red_reserve.round(3).to_string(), "\n")
    print(unit_link_parts.round(1).to_string(), "\n")
    print(offset.round(1).to_string(), "\n")
    print(facts.round(3).to_string())
