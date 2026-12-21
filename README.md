# FWD Insurance Indonesia vs the Life Insurance Market

A review of FWD Insurance Indonesia's conventional business from 2023 to November 2026, compared with the Indonesian life insurance industry. Built only from public data.

**Brief:** [PDF (English)](brief.pdf) | [PDF (Bahasa Indonesia)](brief.id.pdf) | [PowerPoint](brief.pptx)

**README:** English | [Bahasa Indonesia](README.id.md)

## Question

FWD lost Rp1.9 tn in 2023 and is profitable in 2026. What changed, and is it likely to last?

## Key numbers

| | 2023 | 2024 | 2025 | Jan–Nov 2026 |
|---|---:|---:|---:|---:|
| Premium (Rp bn) | 2,402 | 1,934 | 1,574 | 1,775 |
| Premium growth | | -19.5% | -18.6% | +23.7% |
| Unit-link redemptions, % of premium | 68% | 91% | 83% | 40% |
| Acquisition + operating costs, % of premium | 131% | 107% | 52% | 43% |
| Profit before tax (Rp bn) | -1,890 | -786 | -192 | 256 |
| RBC | 259% | 185% | 258% | 329% |

2023 and 2024 are audited. 2025 and 2026 are unaudited. 2026 growth is against Jan–Nov 2025.

## Findings

1. **Growth came late in 2026.** Premium was up 14% in Jan–Aug and 43% in Sep–Nov. October was the biggest month in two years, and also the most expensive one in acquisition cost.
2. **Redemptions were the main problem.** In 2024, 91% of premium went back out as unit-link redemptions, against 41% for the industry. In 2026 it fell to 40%.
3. **Costs fell but are still high.** 43% of premium in 2026, against 26% for the industry.
4. **The profit came despite a weak investment result.** Investment result fell by Rp444 bn. Lower redemptions (+Rp466 bn) and higher net premium (+Rp334 bn) more than covered it.
5. **Capital is stronger.** RBC rose to 329%, helped by Rp200 bn of new capital in 2025 and a shift from shares into government bonds.

## Will it last?

| Driver | View | Why |
|---|---|---|
| Lower costs | Likely to last | Costs fell every year, mostly in operating expenses |
| Capital | Likely to last | RBC 329% after Rp200 bn of new capital |
| Fewer redemptions | Uncertain | Industry surrenders also fell (-12.9%), but FWD's fell more (-34%, Jan–Sep), also as a share of its book (29% to 18% of the premium reserve) |
| Sep–Nov premium growth | Fragile | +43% in three months, with the highest acquisition cost in two years and no visible driver |

Recommendation: plan 2027 on the Jan–Aug growth rate (about 14%), not the Sep–Nov spike, and track redemptions as a share of the premium reserve and acquisition cost per rupiah of new premium every month.

## Charts

**Premium by month**

![Premium by month](images/monthly.png)

**Unit-link redemptions**

![Redemptions](images/redemptions.png)

**What changed in profit**

![Profit bridge](images/profit.png)

## Data sources

| Source | Period | Used for |
|---|---|---|
| FWD monthly financial reports (konvensional) | Dec 2024, Dec 2025, Jan–Nov 2026 | All FWD figures |
| FWD annual financial statements | 2024, 2025 | Cross-checks |
| OJK Statistik Asuransi | Dec 2023, Dec 2024, Jul 2025 | Industry ratios, market share |
| AAJI industry figures (via Kontan, Bisnis Indonesia, Investortrust) | 2025, Jan–Sep 2026 | Industry growth, channels, products |

FWD reports are on fwd.co.id (Laporan Keuangan), OJK files on ojk.go.id. Links to the AAJI articles are in `data/aaji_industry.csv`. Raw files are not in the repo.

## Data checks

| Check | Finding | Action |
|---|---|---|
| FWD 2024, unaudited vs audited | Loss before tax went from Rp417 bn to Rp786 bn after audit | Audited figures for 2023–2024, 2025–2026 treated as provisional |
| FWD 2025 annual report | Uses PSAK 117, not comparable with earlier years | Used the Dec 2025 monthly report instead |
| FWD 2024 investment mix | Mutual funds -Rp3.38 tn, shares +Rp1.94 tn, likely a reclassification | Investment mix compared from 2024 only |
| FWD monthly reports 2026 | Sep 2026 uses commas as thousands separators | Extractor handles both formats |
| OJK Dec 2023 file | No sharia sheets, some accounts with opposite sign | Industry is conventional only, those accounts not used |
| AAJI figures from news | Two articles disagree on 2025 channel numbers | Used the numbers that add up to the total |

Extracted figures for 2024 match the audited 2024 annual report.

## Project structure

```
├── fwd_extract.py     # reads FWD monthly PDFs into a table
├── ojk_extract.py     # combines OJK Excel files and runs data checks
├── analysis.py        # ratios, market share, monthly series, profit bridge
├── deck.py            # builds brief.pptx and brief.id.pptx
├── data/              # AAJI figures with source links
├── output/            # tables produced by the scripts
├── images/            # charts used in this README
└── raw/               # source files (not in the repo)
    ├── fwd/           # monthly_YYYY-MM.pdf
    └── ojk/           # STATISTIK_ASURANSI_*.xlsx
```

## How to run

```
pip install -r requirements.txt
python fwd_extract.py
python ojk_extract.py
python analysis.py
python deck.py
```

`fwd_extract.py` needs `pdftotext` from poppler.

## Limitations

- Public reports do not split FWD's premium by channel or product.
- OJK industry data stops at July 2025. Later industry figures come from AAJI.
- 2026 comparison uses different periods: FWD Jan–Nov, industry Jan–Sep.
- FWD's sharia unit (about Rp27 bn of contributions in 2024) is left out.
