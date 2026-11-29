# Bonus Sales — tangga tier

Jenis: `bonus_sales` (Magang). Aturan cek: `backend/rules/bonus_sales.json`
(tier 1), `bonus_sales_t2.json` (tier 2), `bonus_sales_t3.json` (tier 3).
Lulus bila skor 70 ke atas. Seed sama → 10 sales pertama dan Penjualannya
sama di semua tier. Penjualan selalu kelipatan Rp100.000
(Rp500.000–Rp30.000.000). Empat baris pertama tiap tier dipaksa mewakili
keempat tingkat bonus (di bawah 5 jt, 5–10 jt, 10–20 jt, 20 jt ke atas)
supaya tiap tier melatih semua cabang IF.

Tingkat bonus (IF bertingkat, dari batas terbesar):
penjualan >= Rp20.000.000 → 15%; >= Rp10.000.000 → 10%;
>= Rp5.000.000 → 5%; di bawah itu → 0%.

## Tier pemain (berlaku untuk semua jenis)

- Titik awal dari wawancara: pemula → tier 1, menengah → tier 1, mahir → tier 2,
  dilewati/belum wawancara → tier 1 (diputuskan Wibi 29 Nov 2026).
- Tier dari jabatan: Magang → 1, Staff → 2, Senior/Supervisor/Manager/Direktur → 3.
- Tier efektif pemain = yang lebih besar dari keduanya.
- Jatah hint tetap menurut wawancara (5.7: pemula 3, menengah 2, mahir 1),
  bukan menurut tier.

## Tier 1

- 10 sales (Andi, Budi, Citra, Dewi, Eko, Fitri, Gita, Hadi, Intan, Joko).
- Header: Nama Sales | Penjualan | Bonus % | Bonus (Rp) (baris 1).
  Baris 2–11 data.
- Kolom C "Bonus %" (rumus IF bertingkat dari kolom B);
  kolom D "Bonus (Rp)" (rumus =B*C).
- Baris 12 "Total Penjualan" (jumlah di kolom B, rumus SUM);
  baris 13 "Total Bonus" (jumlah di kolom D, rumus SUM);
  baris 14 "Rata-rata Bonus %" (rata-rata kolom C, rumus AVERAGE);
  baris 15 "Sales Bonus 10% ke atas" (jumlah di kolom C, rumus COUNTIF
  dengan kriteria ">=0,1").
- Tugas: hitung Bonus % dengan IF bertingkat, Bonus (Rp), dan keempat
  ringkasan; format Bonus % sebagai persen, Bonus (Rp) sebagai Rupiah.
- Skill: IF bertingkat, persen.
- Brief: "Pagi! Tolong hitung bonus sales bulan ini ya. Bonus % dari
  penjualan: di bawah Rp5 juta 0%, Rp5–10 juta 5%, Rp10–20 juta 10%,
  Rp20 juta ke atas 15%. Pakai IF bertingkat untuk Bonus %, lalu hitung
  Bonus (Rp) dan ringkasannya. Kirim balik sebelum jam 5."
- Cek (100 poin): Bonus % 20, Bonus (Rp) 20, Total Penjualan 10,
  Total Bonus 10, Rata-rata Bonus % 10, Sales Bonus 10% ke atas 5,
  Bonus % memakai IF 5, Bonus (Rp) diisi rumus 5, Bonus (Rp) berformat
  Rupiah 5, Bonus % berformat persen 5, tanpa error 5.

## Tier 2

- 15 sales (10 tier 1 + Kirana, Lestari, Made, Nadia, Putri).
- Header sama. Baris 2–16 data.
- Baris 17 "Total Penjualan"; 18 "Total Bonus"; 19 "Rata-rata Bonus %";
  20 "Sales Bonus 10% ke atas".
- Tugas: sama seperti tier 1, dengan 15 sales.
- Brief: "Pagi! Tolong hitung bonus sales bulan ini ya. Ada 15 sales —
  Bonus % dari penjualan: di bawah Rp5 juta 0%, Rp5–10 juta 5%,
  Rp10–20 juta 10%, Rp20 juta ke atas 15%. Pakai IF bertingkat, lalu
  hitung Bonus (Rp) dan ringkasannya. Kirim balik sebelum jam 5."
- Cek (100 poin): pembagian poin sama seperti tier 1 (Bonus % 20,
  Bonus (Rp) 20, Total Penjualan 10, Total Bonus 10, Rata-rata 10,
  Sales 10% ke atas 5, IF 5, rumus 5, Rupiah 5, persen 5, tanpa error 5).

## Tier 3

- 20 sales (15 tier 2 + Rizky, Sari, Tono, Wulan, Yudi).
- Header sama. Baris 2–21 data.
- Baris 22 "Total Penjualan"; 23 "Total Bonus"; 24 "Rata-rata Bonus %";
  25 "Sales Bonus 10% ke atas".
- Tugas: sama seperti tier 1, dengan 20 sales.
- Brief: "Pagi! Tolong hitung bonus sales bulan ini ya. Ada 20 sales —
  Bonus % dari penjualan: di bawah Rp5 juta 0%, Rp5–10 juta 5%,
  Rp10–20 juta 10%, Rp20 juta ke atas 15%. Pakai IF bertingkat, lalu
  hitung Bonus (Rp) dan ringkasannya. Kirim balik sebelum jam 5."
- Cek (100 poin): pembagian poin sama seperti tier 1.

## Catatan pemeriksa

- Evaluator baru `if_bertingkat` (7.7): membaca kolom rujukan (B) dan
  memakai batas pertama yang terpenuhi dari daftar yang urut dari
  terbesar; bila tidak ada, pakai `lainnya`.
- Evaluator `kali` (Bonus Rp = B*C) dan `hitung_bersyarat` (hitung
  Bonus % >= 0,1) memakai nilai rujukan dari cek `value_each` lain
  bila kolomnya bukan data seed (7.7) — sebelumnya keduanya hanya
  membaca data seed.
- `data_diubah`: baris ringkasan "Total Penjualan", "Total Bonus",
  dan "Rata-rata Bonus %" dilewati (label berawalan Total/Rata-rata);
  baris "Sales Bonus 10% ke atas" tidak dilewati, tapi nilainya tidak
  bergantung pada nama sales, jadi perubahan nama tetap terdeteksi
  lewat baris data.
- Format Rupiah hanya dicek pada kolom D baris data (D2:D<akhir>),
  bukan pada sel Total Bonus — kolom D punya sel kosong di baris
  "Total Penjualan" sehingga rangenya tidak bisa mencakup baris
  ringkasan.
