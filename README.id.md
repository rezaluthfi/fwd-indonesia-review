# FWD Insurance Indonesia dibanding pasar asuransi jiwa

[English](README.md)

Analisis bisnis konvensional FWD Insurance Indonesia dari 2023 sampai November 2026, dibandingkan dengan industri asuransi jiwa Indonesia. Semua datanya publik: laporan keuangan bulanan FWD, Statistik Asuransi OJK, dan data industri AAJI.

Pertanyaannya: FWD rugi Rp1,9 triliun pada 2023 dan sudah untung pada 2026. Apa yang berubah, dan apakah ini bisa bertahan?

Hasil: [brief.id.pdf](brief.id.pdf) (11 slide, juga tersedia sebagai [brief.id.pptx](brief.id.pptx)). Versi bahasa Inggris: [brief.pdf](brief.pdf).

## Temuan

| | 2023 | 2024 | 2025 | Jan–Nov 2026 |
|---|---|---|---|---|
| Premi (Rp miliar) | 2.402 | 1.934 | 1.574 | 1.775 (+23,7%) |
| Klaim penebusan unit, % premi | 68% | 91% | 83% | 40% |
| Biaya akuisisi + beban usaha, % premi | 131% | 107% | 52% | 43% |
| Laba sebelum pajak (Rp miliar) | -1.890 | -786 | -192 | 256 |
| RBC | 259% | 185% | 258% | 329% |

2023 dan 2024 sudah diaudit. 2025 dan 2026 belum diaudit.

1. **Premi turun sepertiga dalam dua tahun, lalu naik 23,7% pada Jan–Nov 2026.** Sebagian besar datang belakangan: +14% di Jan–Agu, +43% di Sep–Nov. Oktober jadi bulan terbesar dalam dua tahun (Rp280 miliar) sekaligus yang paling mahal (biaya akuisisi Rp65 miliar). Industri tumbuh 6,5% pada Jan–Sep 2026 (AAJI). Pangsa FWD di premi asuransi jiwa konvensional turun dari 1,53% (2023) menjadi 0,98% (2025).
2. **Masalah utamanya penebusan unit-link.** Pada 2024, 91% premi keluar lagi sebagai klaim penebusan unit, sedangkan industri 41%. Pada Jan–Nov 2026 tinggal 40%, atau Rp466 miliar lebih kecil dari tahun sebelumnya.
3. **Biaya turun jauh, tapi masih tinggi.** Biaya akuisisi dan beban usaha 131% dari premi pada 2023 (termasuk "beban usaha lainnya" Rp1,48 triliun) dan 43% pada Jan–Nov 2026. Industri 26% pada 2024.
4. **Laba muncul walaupun hasil investasi lemah.** Hasil investasi Jan–Nov 2026 -Rp101 miliar, turun Rp444 miliar. Penebusan yang lebih kecil (+Rp466 miliar) dan premi neto yang lebih besar (+Rp334 miliar) menutupinya.
5. **Permodalan lebih kuat.** RBC naik dari 185% ke 329%, dengan tambahan modal Rp200 miliar pada 2025 dan pergeseran dari saham ke SBN (65% dari investasi pada Nov 2026, dari 49% setahun sebelumnya).

![Premi per bulan](images/monthly.id.png)

![Penebusan](images/redemptions.id.png)

![Perubahan laba](images/profit.id.png)

## Pengecekan data

| Cek | Temuan | Penanganan |
|---|---|---|
| FWD 2024 bulanan (belum audit) vs audit | Rugi sebelum pajak berubah dari Rp417 miliar ke Rp786 miliar setelah audit, sebagian besar dari tambahan beban usaha lainnya Rp340 miliar | Pakai angka audit untuk 2023 dan 2024. 2025 dan 2026 dianggap sementara |
| Laporan tahunan FWD 2025 | Memakai PSAK 117, tidak bisa dibandingkan dengan tahun sebelumnya | Pakai laporan bulanan Desember 2025 yang formatnya masih lama |
| Komposisi investasi FWD 2024 | Reksa dana -Rp3,38 triliun, saham +Rp1,94 triliun dalam setahun, kemungkinan reklasifikasi | Komposisi investasi dibandingkan mulai 2024 saja |
| File OJK Desember 2023 | Tidak ada sheet syariah. Premi reasuransi, klaim reasuransi, dan pajak tandanya terbalik dibanding 2024 | Industri hanya konvensional. Akun-akun itu tidak dipakai |
| Laporan bulanan FWD Jan–Nov 2026 | Total year-to-date tidak pernah turun. Laporan September 2026 memakai koma sebagai pemisah ribuan, yang lain titik | Script ekstraksi menangani keduanya |
| Angka AAJI dari berita | Dua artikel memberi angka berbeda untuk bancassurance dan kanal alternatif 2025 | Pakai angka yang jumlahnya sama dengan total yang dilaporkan |

Hasil ekstraksi juga dicocokkan dengan laporan tahunan 2024 yang sudah diaudit: premi, laba sebelum pajak, total aset, klaim penebusan unit, dan RBC sama dengan kolom 2024 di laporan bulanan Desember 2025.

## Cara kerja

```
raw/fwd/   laporan bulanan FWD (PDF), diganti nama jadi monthly_YYYY-MM.pdf
raw/ojk/   Statistik Asuransi OJK (Excel)
data/      angka industri AAJI yang diketik dari berita, lengkap dengan link
```

1. `fwd_extract.py` membaca laporan bulanan FWD dengan `pdftotext -layout` dan mengambil sekitar 40 pos. Tiap laporan punya dua kolom (bulan yang sama tahun lalu dan tahun ini), jadi 13 laporan mencakup setiap bulan dari Januari 2025 sampai November 2026, plus akhir tahun 2023 dan 2024. Angka bulanan = total year-to-date dikurangi bulan sebelumnya.
2. `ojk_extract.py` menggabungkan file OJK menjadi satu tabel bulanan dan menjalankan pengecekan (total year-to-date yang turun, saldo yang melonjak lalu kembali, akun yang tandanya berubah antartahun).
3. `analysis.py` menghitung rasio, pangsa pasar, dan perubahan laba, serta membandingkan angka 2024 sebelum dan sesudah audit.
4. `deck.py` membuat `brief.pptx` (bahasa Inggris) dan `brief.id.pptx` (bahasa Indonesia) dari tabel di `output/`.

```
pip install -r requirements.txt
python fwd_extract.py
python ojk_extract.py
python analysis.py
python deck.py
```

`pdftotext` ada di paket poppler (`apt install poppler-utils`, atau paket poppler untuk Windows).

## File yang dipakai

- FWD Insurance Indonesia, Ringkasan Laporan Keuangan Bulanan Konvensional: Desember 2024, Desember 2025, Januari sampai November 2026 (fwd.co.id, Laporan Keuangan)
- Laporan keuangan tahunan FWD Insurance Indonesia 2024 dan 2025 (untuk pengecekan)
- Statistik Asuransi OJK: Desember 2023, Desember 2024, Juli 2025 (ojk.go.id)
- Angka AAJI 2025 dan Jan–Sep 2026 dari Kontan, Bisnis Indonesia, dan Investortrust. Link ada di `data/aaji_industry.csv`

File mentah tidak disertakan di repo. Unduh dari situs di atas.

## Keterbatasan

- Laporan publik tidak memisahkan premi FWD per kanal atau produk, jadi belum bisa dilihat apa yang mendorong lonjakan sejak September.
- OJK pindah ke portal data baru setelah Juli 2025, jadi data industri OJK berhenti di sana. Data industri 2025 dan 2026 dari AAJI, yang untuk 2026 menggabungkan konvensional dan syariah.
- Perbandingan 2026 memakai periode berbeda: FWD Jan–Nov, industri Jan–Sep.
- Unit syariah FWD kecil (kontribusi sekitar Rp27 miliar pada 2024, dibanding premi konvensional Rp1,9 triliun) dan tidak dimasukkan.
