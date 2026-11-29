# Rekap Penjualan Mingguan — tangga tier

Jenis: `rekap_penjualan` (Magang). Aturan cek: `backend/rules/rekap_penjualan.json`
(tier 1), `rekap_penjualan_t2.json` (tier 2), `rekap_penjualan_t3.json` (tier 3).
Lulus bila skor 70 ke atas. Seed sama → 10 baris pertama sama di semua tier
(kecuali baris paksa, tidak ada di jenis ini).

## Tier pemain (berlaku untuk semua jenis)

- Titik awal dari wawancara: pemula → tier 1, menengah → tier 1, mahir → tier 2,
  dilewati/belum wawancara → tier 1 (diputuskan Wibi 29 Nov 2026).
- Tier dari jabatan: Magang → 1, Staff → 2, Senior/Supervisor/Manager/Direktur → 3.
- Tier efektif pemain = yang lebih besar dari keduanya.
- Jatah hint tetap menurut wawancara (5.7: pemula 3, menengah 2, mahir 1),
  bukan menurut tier.

## Tier 1

- 10 produk (Kopi Bubuk, Teh Celup, Gula Pasir, Beras Premium, Minyak Goreng,
  Tepung Terigu, Susu UHT, Mie Instan, Sabun Mandi, Sampo).
- Header: Produk | Qty | Harga | Total. Baris 2–11 data (Qty 5–50,
  Harga 2.000–21.500 kelipatan 500, Total kosong).
- Baris 12 "Total Penjualan", baris 13 "Rata-rata".
- Skill: perkalian, SUM, AVERAGE.
- Brief: "Pagi! Tolong rekap penjualan minggu ini ya. Isi kolom Total, lalu
  hitung total seluruh penjualan dan rata-rata per produk. Kirim balik
  sebelum jam 5."
- Cek (100 poin): Total per produk 30, Total rumus 15, Total Penjualan 20,
  Total rumus SUM 10, Rata-rata 15, Rata-rata rumus AVERAGE 5, tanpa error 5.

## Tier 2

- 15 produk (10 tier 1 + Kecap Manis, Saus Sambal, Kopi Sachet, Teh Botol,
  Gula Merah).
- Header: Produk | Qty | Harga | Total | Diskon % | Total Setelah Diskon.
  Baris 2–16 data (Diskon 0/5/10/15 %).
- Baris 17 "Total Penjualan", baris 18 "Rata-rata" (keduanya di kolom
  Total dan Total Setelah Diskon).
- Skill baru: persen (Total Setelah Diskon = Total × (1 − Diskon)).
- Brief: "Pagi! Tolong rekap penjualan minggu ini ya. Isi kolom Total dan
  Total Setelah Diskon, lalu hitung total dan rata-rata keduanya. Kirim
  balik sebelum jam 5."
- Cek (100 poin): Total per produk 20, Total rumus 10, Total Setelah Diskon 15,
  Total Setelah Diskon rumus 10, Total Penjualan (Total) 5, Total rumus SUM 5,
  Total Penjualan (Setelah Diskon) 5, Total Setelah Diskon rumus SUM 5,
  Rata-rata (Total) 5, Rata-rata rumus AVERAGE 5, Rata-rata (Setelah Diskon) 5,
  Rata-rata Setelah Diskon rumus AVERAGE 5, tanpa error 5.

## Tier 3

- 25 produk (15 tier 2 + Beras Ketan, Minyak Zaitun, Tepung Maizena,
  Susu Cokelat, Mie Telur, Sabun Cuci, Sampo Bayi, Pasta Gigi, Tisu Basah,
  Deterjen).
- Header: Produk | Qty | Harga | Total | Kategori. Baris 2–26 data.
  Kategori: Makanan (12), Minuman (6), Perawatan (7).
- Sebagian Harga bertipe teks: produk ke-5, 10, 15, 20, 25 (baris 6, 11, 16,
  21, 26) — Harga tertulis sebagai teks angka (mis. "12500"), rumus harus
  tetap jalan (Excel mengubah teks angka saat dikali).
- Baris 27 "Subtotal Makanan", 28 "Subtotal Minuman", 29 "Subtotal Perawatan"
  (kolom Total, rumus SUMIF); baris 30 "Total Penjualan", 31 "Rata-rata".
- Skill baru: SUMIF, kerapian data (teks angka).
- Brief: "Pagi! Tolong rekap penjualan minggu ini ya. Ada 25 produk dalam
  3 kategori — isi kolom Total, lalu subtotal tiap kategori, total, dan
  rata-rata. Sebagian harga tertulis sebagai teks, jadi pastikan rumusnya
  tetap jalan. Kirim balik sebelum jam 5."
- Cek (100 poin): Total per produk 20, Total rumus 10, Subtotal per kategori 20,
  Subtotal rumus SUMIF 10, Total Penjualan 10, Total rumus SUM 5, Rata-rata 10,
  Rata-rata rumus AVERAGE 5, tanpa error 10.
