# FWD Insurance Indonesia vs the life insurance market

[Bahasa Indonesia](README.id.md)

A review of FWD Insurance Indonesia's conventional business from 2023 to November 2026, compared with the Indonesian life insurance industry. Everything comes from public data: FWD's monthly financial reports, OJK insurance statistics and AAJI industry figures.

The question: FWD made a Rp1.9 tn loss in 2023 and is profitable in 2026. What changed, and is it likely to last?

Output: [brief.pdf](brief.pdf) (11 slides, also as [brief.pptx](brief.pptx)). Indonesian version: [brief.id.pdf](brief.id.pdf).

## Findings

| | 2023 | 2024 | 2025 | Jan–Nov 2026 |
|---|---|---|---|---|
| Premium (Rp bn) | 2,402 | 1,934 | 1,574 | 1,775 (+23.7%) |
| Unit-link redemptions, % of premium | 68% | 91% | 83% | 40% |
| Acquisition + operating costs, % of premium | 131% | 107% | 52% | 43% |
| Profit before tax (Rp bn) | -1,890 | -786 | -192 | 256 |
| RBC | 259% | 185% | 258% | 329% |

2023 and 2024 are audited. 2025 and 2026 are unaudited.

1. **Premium fell by a third in two years, then grew 23.7% in Jan–Nov 2026.** Most of it came late: +14% in Jan–Aug, +43% in Sep–Nov, with October the biggest month in two years (Rp280 bn) and also the most expensive one (Rp65 bn of acquisition cost). The industry grew 6.5% in Jan–Sep 2026 (AAJI). FWD's share of conventional life premium went from 1.53% in 2023 to 0.98% in 2025.
2. **Redemptions were the main problem.** In 2024, 91% of premium went back out as unit-link redemptions, against 41% for the industry. In Jan–Nov 2026 it was 40%, Rp466 bn less than a year earlier.
3. **Costs came down a lot but are still high.** Acquisition and operating costs were 131% of premium in 2023 (including a Rp1.48 tn "other operating expense") and 43% in Jan–Nov 2026. The industry was at 26% in 2024.
4. **The profit came despite a weak investment result.** Investment result was -Rp101 bn in Jan–Nov 2026, down Rp444 bn. Fewer redemptions (+Rp466 bn) and higher net premium (+Rp334 bn) more than made up for it.
5. **Capital is stronger.** RBC went from 185% to 329%, with Rp200 bn of new capital in 2025 and a shift from shares into government bonds (65% of investments in Nov 2026, from 49% a year earlier).

![Premium by month](images/monthly.png)

![Redemptions](images/redemptions.png)

![Profit bridge](images/profit.png)

## Data checks

| Check | What I found | How I handled it |
|---|---|---|
| FWD 2024 monthly (unaudited) vs audited | Loss before tax went from Rp417 bn to Rp786 bn after audit, mostly Rp340 bn of extra other operating expense | Audited figures for 2023 and 2024. 2025 and 2026 are treated as provisional |
| FWD 2025 annual report | Uses PSAK 117, not comparable with earlier years | Used the December 2025 monthly report, which keeps the old format |
| FWD 2024 investment mix | Mutual funds -Rp3.38 tn, shares +Rp1.94 tn in one year, likely a reclassification | Investment mix compared from 2024 only |
| OJK December 2023 file | No sharia sheets. Reinsurance premium, reinsurance claims and tax have the opposite sign to 2024 | Industry is conventional only. Those accounts are not used |
| FWD monthly reports, Jan–Nov 2026 | Year-to-date totals never go down. The September 2026 report uses commas as thousands separators, the others use dots | The extractor handles both |
| AAJI figures from news | Two articles give different numbers for bancassurance and alternative channels in 2025 | Used the numbers that add up to the reported total |

The extraction was also checked against the audited 2024 annual report: premium, profit before tax, total assets, unit redemptions and RBC match the 2024 column of the December 2025 monthly report.

## How it works

```
raw/fwd/   FWD monthly reports (PDF), renamed to monthly_YYYY-MM.pdf
raw/ojk/   OJK Statistik Asuransi (Excel)
data/      AAJI industry figures typed from news articles, with links
```

1. `fwd_extract.py` reads each FWD monthly report with `pdftotext -layout` and pulls about 40 line items. Each report has two columns (same month last year and this month), so the 13 reports cover every month from January 2025 to November 2026 plus the 2023 and 2024 year ends. Monthly figures are the year-to-date total minus the month before.
2. `ojk_extract.py` combines the OJK files into one monthly table and runs checks (year-to-date totals that go down, balances that jump and reverse, accounts that change sign between years).
3. `analysis.py` builds the ratios, market share and the profit bridge, and compares the audited and unaudited 2024 figures.
4. `deck.py` builds `brief.pptx` (English) and `brief.id.pptx` (Indonesian) from the tables in `output/`.

```
pip install -r requirements.txt
python fwd_extract.py
python ojk_extract.py
python analysis.py
python deck.py
```

`pdftotext` comes with poppler (`apt install poppler-utils`, or the poppler package for Windows).

## Files used

- FWD Insurance Indonesia, Ringkasan Laporan Keuangan Bulanan Konvensional: December 2024, December 2025, January to November 2026 (fwd.co.id, Laporan Keuangan)
- FWD Insurance Indonesia annual financial statements 2024 and 2025 (for cross-checks)
- OJK Statistik Asuransi: December 2023, December 2024, July 2025 (ojk.go.id)
- AAJI figures for 2025 and Jan–Sep 2026, as reported by Kontan, Bisnis Indonesia and Investortrust. Links are in `data/aaji_industry.csv`

Raw files are not included in the repo. Download them from the sites above.

## Limitations

- Public reports do not split FWD's premium by channel or product, so I cannot say what drove the jump from September.
- OJK moved to a new data portal after July 2025, so OJK industry figures stop there. 2025 and 2026 industry figures come from AAJI, which covers conventional and sharia together for 2026.
- The 2026 comparison uses different periods: FWD Jan–Nov, industry Jan–Sep.
- FWD's sharia unit is small (contributions of about Rp27 bn in 2024, against Rp1.9 tn of conventional premium) and is left out.
