# FWD Insurance Indonesia dibanding Pasar Asuransi Jiwa

Tinjauan bisnis konvensional FWD Insurance Indonesia dari 2023 sampai November 2026, dibandingkan dengan industri asuransi jiwa Indonesia. Hanya memakai data publik.

**Brief:** [PDF (Bahasa Indonesia)](brief.id.pdf) | [PDF (English)](brief.pdf) | [PowerPoint](brief.id.pptx)

**README:** [English](README.md) | Bahasa Indonesia

## Pertanyaan

FWD rugi Rp1,9 triliun pada 2023 dan sudah untung pada 2026. Apa yang berubah, dan apakah ini bisa bertahan?

## Angka utama

| | 2023 | 2024 | 2025 | Jan–Nov 2026 |
|---|---:|---:|---:|---:|
| Premi (Rp miliar) | 2.402 | 1.934 | 1.574 | 1.775 |
| Pertumbuhan premi | | -19,5% | -18,6% | +23,7% |
| Penebusan unit-link, % premi | 68% | 91% | 83% | 40% |
| Biaya akuisisi + beban usaha, % premi | 131% | 107% | 52% | 43% |
| Laba sebelum pajak (Rp miliar) | -1.890 | -786 | -192 | 256 |
| RBC | 259% | 185% | 258% | 329% |

2023 dan 2024 sudah diaudit. 2025 dan 2026 belum. Pertumbuhan 2026 dibanding Jan–Nov 2025.

## Temuan

1. **Pertumbuhan 2026 datang belakangan.** Premi naik 14% di Jan–Agu dan 43% di Sep–Nov. Oktober jadi bulan terbesar dalam dua tahun, sekaligus yang biaya akuisisinya paling mahal.
2. **Masalah utamanya penebusan.** Pada 2024, 91% premi keluar lagi sebagai penebusan unit-link, sedangkan industri 41%. Di 2026 turun ke 40%.
3. **Biaya turun, tapi masih tinggi.** 43% dari premi di 2026, industri 26%.
4. **Laba muncul walaupun hasil investasi lemah.** Hasil investasi turun Rp444 miliar. Penebusan yang lebih kecil (+Rp466 miliar) dan premi neto yang lebih besar (+Rp334 miliar) lebih dari cukup untuk menutupinya.
5. **Permodalan lebih kuat.** RBC naik ke 329%, dibantu tambahan modal Rp200 miliar pada 2025 dan pergeseran dari saham ke SBN.

## Apakah bisa bertahan?

| Pendorong | Penilaian | Alasan |
|---|---|---|
| Biaya lebih rendah | Kemungkinan bertahan | Biaya turun setiap tahun, terutama di beban usaha |
| Permodalan | Kemungkinan bertahan | RBC 329% setelah tambahan modal Rp200 miliar |
| Penebusan lebih sedikit | Belum pasti | Surrender industri juga turun (-12,9%), tapi FWD turun lebih banyak (-34%, Jan–Sep), juga terhadap ukuran portofolionya (29% ke 18% dari cadangan premi) |
| Pertumbuhan premi Sep–Nov | Rapuh | +43% dalam tiga bulan, dengan biaya akuisisi tertinggi dalam dua tahun dan pendorong yang tidak terlihat |

Rekomendasi: susun rencana 2027 dengan laju pertumbuhan Jan–Agu (sekitar 14%), bukan lonjakan Sep–Nov, dan pantau setiap bulan penebusan terhadap cadangan premi serta biaya akuisisi per rupiah premi baru.

## Grafik

**Premi per bulan**

![Premi per bulan](images/monthly.id.png)

**Penebusan unit-link**

![Penebusan](images/redemptions.id.png)

**Perubahan laba**

![Perubahan laba](images/profit.id.png)

## Sumber data

| Sumber | Periode | Dipakai untuk |
|---|---|---|
| Laporan keuangan bulanan FWD (konvensional) | Des 2024, Des 2025, Jan–Nov 2026 | Semua angka FWD |
| Laporan keuangan tahunan FWD | 2024, 2025 | Pengecekan silang |
| Statistik Asuransi OJK | Des 2023, Des 2024, Jul 2025 | Rasio industri, pangsa pasar |
| Data industri AAJI (via Kontan, Bisnis Indonesia, Investortrust) | 2025, Jan–Sep 2026 | Pertumbuhan industri, kanal, produk |

Laporan FWD ada di fwd.co.id (Laporan Keuangan), file OJK di ojk.go.id. Link artikel AAJI ada di `data/aaji_industry.csv`. File mentah tidak disertakan di repo.

## Pengecekan data

| Cek | Temuan | Tindakan |
|---|---|---|
| FWD 2024, sebelum vs sesudah audit | Rugi sebelum pajak berubah dari Rp417 miliar ke Rp786 miliar setelah audit | Pakai angka audit untuk 2023–2024, 2025–2026 dianggap sementara |
| Laporan tahunan FWD 2025 | Memakai PSAK 117, tidak bisa dibandingkan dengan tahun sebelumnya | Pakai laporan bulanan Des 2025 |
| Komposisi investasi FWD 2024 | Reksa dana -Rp3,38 triliun, saham +Rp1,94 triliun, kemungkinan reklasifikasi | Komposisi investasi dibandingkan mulai 2024 |
| Laporan bulanan FWD 2026 | Laporan Sep 2026 memakai koma sebagai pemisah ribuan | Script ekstraksi menangani kedua format |
| File OJK Des 2023 | Tidak ada sheet syariah, beberapa akun tandanya terbalik | Industri hanya konvensional, akun itu tidak dipakai |
| Angka AAJI dari berita | Dua artikel berbeda untuk angka kanal 2025 | Pakai angka yang jumlahnya sama dengan total |

Angka 2024 hasil ekstraksi sama dengan laporan tahunan 2024 yang sudah diaudit.

## Struktur proyek

```
├── fwd_extract.py     # membaca PDF laporan bulanan FWD menjadi tabel
├── ojk_extract.py     # menggabungkan file Excel OJK dan menjalankan pengecekan
├── analysis.py        # rasio, pangsa pasar, data bulanan, perubahan laba
├── deck.py            # membuat brief.pptx dan brief.id.pptx
├── data/              # angka AAJI beserta link sumber
├── output/            # tabel hasil script
├── images/            # grafik untuk README
└── raw/               # file sumber (tidak ada di repo)
    ├── fwd/           # monthly_YYYY-MM.pdf
    └── ojk/           # STATISTIK_ASURANSI_*.xlsx
```

## Cara menjalankan

```
pip install -r requirements.txt
python fwd_extract.py
python ojk_extract.py
python analysis.py
python deck.py
```

`fwd_extract.py` butuh `pdftotext` dari poppler.

## Keterbatasan

- Laporan publik tidak memisahkan premi FWD per kanal atau produk.
- Data industri OJK berhenti di Juli 2025. Data industri setelahnya dari AAJI.
- Perbandingan 2026 memakai periode berbeda: FWD Jan–Nov, industri Jan–Sep.
- Unit syariah FWD (kontribusi sekitar Rp27 miliar pada 2024) tidak dimasukkan.
