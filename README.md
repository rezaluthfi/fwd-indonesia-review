# FWD Insurance Indonesia vs the Life Insurance Market

A review of FWD Insurance Indonesia's conventional business from 2023 to November 2026, compared with the Indonesian life insurance industry. Built only from public data.

**Brief:** [PDF (English)](brief.pdf) | [PDF (Bahasa Indonesia)](brief.id.pdf) | [PowerPoint](brief.pptx)

**README:** English | [Bahasa Indonesia](README.id.md)

## Question

FWD lost Rp1.9 tn in 2023 and is back to a pre-tax profit in 2026. What changed, and is it likely to last?

## Key numbers

| | 2023 | 2024 | 2025 | Jan–Nov 2026 |
|---|---:|---:|---:|---:|
| Premium (Rp bn) | 2,402 | 1,934 | 1,574 | 1,775 |
| Premium growth | | -19.5% | -18.6% | +23.7% |
| Unit-link redemptions, % of premium | 68% | 91% | 83% | 40% |
| Acquisition + operating costs, % of premium | 131% | 107% | 52% | 43% |
| Profit before tax (Rp bn) | -1,890 | -786 | -192 | 256 |
| Total comprehensive income (Rp bn) | -1,880 | -833 | -121 | -10 |
| RBC | 259% | 185% | 258% | 329% |

2023 and 2024 are audited. 2025 and 2026 are unaudited. 2026 growth is against Jan–Nov 2025.

## Findings

1. **Growth came late in 2026.** Premium was up 14% in Jan–Aug and 43% in Sep–Nov. The acquisition cost rate stayed about the same (17% vs 18% of premium).
2. **Redemptions fell sharply.** In 2024, 91% of premium went back out as unit-link redemptions, against 41% for the industry. In Jan–Nov 2026 it was 40%. For Jan–Oct 2026, the latest month with industry data, FWD was at 43% and the industry at 31%. Relative to the premium reserve, redemptions fell from 29% to 18%.
3. **Profit before tax rose Rp389 bn, mostly from higher net premium (+Rp334 bn).** Redemptions, investment result and asset value change largely offset each other because the unit-link fund belongs to customers. Together they added Rp147 bn.
4. **The profit is uneven and the total result is still a loss.** May 2026 gave 52% of the Rp256 bn pre-tax profit. After other comprehensive income of -Rp252 bn, total comprehensive income for Jan–Nov 2026 is -Rp10 bn. The whole industry saw the same pattern: in Jan–Oct, other comprehensive income went from +Rp9.2 tn to -Rp17.4 tn. Other income, down from Rp419 bn to Rp307 bn, was the biggest drag on FWD's profit.
5. **Costs fell a lot from 2023 to 2025, then stayed flat.** Rp3.15 tn in 2023, Rp812 bn in 2025. In 2026 the rupiah cost was flat (Rp771 bn vs Rp767 bn), so the ratio fell only because premium grew.
6. **Capital is stronger, but the ratio moved a lot.** Rp200 bn of new capital in Nov 2025 lifted RBC from 182% to 289%. It fell to 191% by Apr 2026, rose with the May profit, and jumped from 253% to 329% in Nov 2026. That month equity rose Rp76 bn more than comprehensive income, straight into retained earnings, and a Rp221 bn direct investment appeared. The report does not explain either. Government bonds went from 49% to 65% of investments (industry 45%), and the capital needed for market risk rose from Rp15 bn to Rp74 bn.

## Will it last?

| Driver | View | Why |
|---|---|---|
| Cost base | Likely to last | Rupiah cost fell from Rp3.15 tn (2023) to Rp812 bn (2025). Flat in 2026, so further gains need premium growth |
| Capital | Likely to last | RBC never went below 191% in 2026. But the jump to 329% came with a Rp76 bn entry the report does not explain, and the capital needed for market risk rose from Rp15 bn to Rp74 bn |
| Premium growth | Uncertain | +14% in Jan–Aug, +43% in Sep–Nov at a similar cost rate. The driver is not visible in public data |
| Fewer redemptions | Uncertain | Industry unit-link redemptions also fell (-9.1%), but FWD's fell more (-37%, Jan–Oct) |
| Profit | Uneven | 52% of the pre-tax profit came in May, and total comprehensive income is still -Rp10 bn |

What I would watch, based on public data: I would plan 2027 around the Jan–Aug growth rate (about 14%) until the Sep–Nov jump is explained, and judge results on total comprehensive income, not pre-tax profit alone. Each month I would track additions to the premium reserve, other comprehensive income, and redemptions as a share of the premium reserve.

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
| OJK Statistik Asuransi (Excel) | Dec 2023, Dec 2024, Jul 2025 | Industry ratios, market share |
| OJK Portal Data, conventional life insurers | Dec 2023, Dec 2025, Jan–Oct 2025 and 2026 | Industry ratios, market share, investment mix after Jul 2025 |
| AAJI industry figures (via Kontan, Bisnis Indonesia, Investortrust) | 2025, Jan–Sep 2026 | Market overview by channel and product |

FWD reports are on fwd.co.id (Laporan Keuangan), OJK Excel files on ojk.go.id. From August 2025 OJK publishes its insurance statistics only on the Portal Data (data.ojk.go.id/SJKPublic). The portal figures used here are in `data/ojk_portal_life.csv`, with the dataset links. Links to the AAJI articles are in `data/aaji_industry.csv`. Raw files are not in the repo.

## Data checks

| Check | Finding | Action |
|---|---|---|
| Extraction from PDF | 80 line items per report, tested against 17 accounting identities. Largest gap Rp2 million | Script stops if an item is missing or a check fails |
| FWD 2024, unaudited vs audited | Loss before tax went from Rp417 bn to Rp786 bn after audit | Audited figures for 2023–2024, 2025–2026 treated as provisional |
| Unit-link lines | Each month in 2026, the balance-sheet reserve change matched the reserve charge plus asset value change within Rp9 bn | Redemptions, investment result and asset value change shown as one item in the profit bridge |
| Equity roll-forward | Jan–Oct 2026: each month, the change in equity equals comprehensive income. Nov 2026: equity rose Rp76 bn more, booked in retained earnings (`output/fwd_equity_check.csv`) | Kept as reported, listed as a question for internal data |
| FWD 2025 annual report | Uses PSAK 117, not comparable with earlier years | Used the Dec 2025 monthly report instead |
| FWD 2024 investment mix | Mutual funds -Rp3.38 tn, shares +Rp1.94 tn, likely a reclassification | Investment mix compared from 2024 only |
| OJK Dec 2023 file | No sharia sheets, some accounts with opposite sign | Industry is conventional only, those accounts not used |
| OJK Portal Data vs Excel | Same figures for Dec 2024 and Jul 2025 (`output/ojk_portal_check.csv`). Dec 2023 on the portal is about 1% higher (premium Rp159.0 tn vs Rp157.3 tn), likely a later revision | Portal Data for 2023 and after Jul 2025, Excel for 2024 to Jul 2025. With the revised 2023 base, industry premium growth in 2024 is +2.3% |
| AAJI figures from news | Two articles disagree on 2025 channel numbers | Used the numbers that add up to the total |

Extracted figures for 2024 match the audited 2024 annual report.

## Project structure

```
├── fwd_extract.py     # reads FWD monthly PDFs into a table
├── ojk_extract.py     # combines OJK Excel files and runs data checks
├── analysis.py        # ratios, market share, monthly series, profit bridge
├── deck.py            # builds brief.pptx and brief.id.pptx
├── data/              # AAJI figures and OJK Portal Data figures, with source links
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

`fwd_extract.py` needs `pdftotext` from poppler. Other versions (for example Xpdf) lay out the text differently, and the script will stop with an error instead of reading wrong numbers.

## Limitations

- Public reports do not split FWD's premium by channel or product.
- The latest industry month on the OJK portal is October 2026, so 2026 industry comparisons are Jan–Oct while FWD is Jan–Nov.
- The market overview by channel and product comes from AAJI figures reported in the news, which cover conventional and sharia insurers.
- FWD's sharia unit (about Rp27 bn of contributions in 2024) is left out.
