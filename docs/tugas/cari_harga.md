# Cari Harga — tangga tier

Jenis: `cari_harga` (Staff). Aturan cek: `backend/rules/cari_harga.json`
(tier 1), `cari_harga_t2.json` (tier 2), `cari_harga_t3.json` (tier 3).
Lulus bila skor 70 ke atas. Seed sama → 10 baris pertama sama di semua
tier. Tabel harga acuan (kolom F–G, baris 2–21) tetap di semua tier:
20 barang berkode BRG-01 s.d. BRG-20, harga kelipatan Rp5.000
(Rp15.000–Rp295.000), 10 dari 20 harga di atas Rp100.000. Empat baris
pertama tiap tier dipaksa berkode BRG-05, BRG-01, BRG-11, BRG-20
supaya tiap tier melatih harga di atas dan di bawah Rp100.000.

Rumus harga satuan (cari dari tabel acuan, harus cocok persis):
`Harga Satuan = VLOOKUP(Kode Barang, $F$2:$G$21, 2, FALSE)` — atau
`XLOOKUP(Kode Barang, $F$2:$F$21, $G$2:$G$21)`. Total Harga per baris
`Jumlah * Harga Satuan`.

## Tier pemain (berlaku untuk semua jenis)

- Titik awal dari wawancara: pemula → tier 1, menengah → tier 1, mahir → tier 2,
  dilewati/belum wawancara → tier 1 (diputuskan Wibi 29 Nov 2026).
- Tier dari jabatan: Magang → 1, Staff → 2, Senior/Supervisor/Manager/Direktur → 3.
- Tier efektif pemain = yang lebih besar dari keduanya.
- Jatah hint tetap menurut wawancara (5.7: pemula 3, menengah 2, mahir 1),
  bukan menurut tier.

## Tier 1

- 10 permintaan (kode diundi dari 20 barang, boleh berulang — barang
  yang sama bisa diminta dua kali dengan jumlah berbeda).
- Header: Kode Barang | Nama Barang | Jumlah | Harga Satuan | Total Harga |
  Kode | Harga (baris 1). Baris 2–11 data; baris 12–21 membawa tabel
  acuan di kolom F–G (baris 16–21 hanya tabel acuan).
- Kolom D "Harga Satuan" (rumus VLOOKUP/XLOOKUP dari kolom A ke tabel
  acuan F–G); kolom E "Total Harga" (rumus C*D).
- Baris 12 "Total Jumlah" (jumlah di kolom C, rumus SUM);
  baris 13 "Total Harga" (jumlah di kolom E, rumus SUM);
  baris 14 "Rata-rata Harga Satuan" (rata-rata kolom D, rumus AVERAGE);
  baris 15 "Barang Harga di Atas 100.000" (jumlah di kolom D, rumus COUNTIF
  dengan kriteria ">100000").
- Tugas: cari Harga Satuan dari tabel harga, hitung Total Harga per baris
  dan keempat ringkasan; format Harga Satuan dan Total Harga sebagai Rupiah.
  Tabel harga di kolom F–G itu acuannya — jangan diubah, VLOOKUP
  membacanya dari sana.
- Skill: VLOOKUP, XLOOKUP.
- Brief: "Pagi! Tolong cari harga barang bulan ini ya. Kode barang sudah ada,
  daftar harganya juga — Harga Satuan itu dicari dari tabel harga pakai
  VLOOKUP (atau XLOOKUP kalau mau). Lalu total harga per baris, total jumlah,
  total harga, rata-rata harga satuan, dan jumlah barang yang harganya di atas
  100.000. Kirim balik sebelum jam 5."
- Cek (100 poin): Harga Satuan 20, Total Harga per baris 15, Total Jumlah 10,
  Total Harga 15, Rata-rata Harga Satuan 10, Barang Harga di Atas 100.000 5,
  Harga Satuan memakai VLOOKUP atau XLOOKUP 5, Harga Satuan diisi rumus 5,
  Harga Satuan berformat Rupiah 5, Total Harga berformat Rupiah 5,
  tanpa error 5.

## Tier 2

- 15 permintaan (10 tier 1 + 5 berikutnya, kode dan jumlah sama untuk
  10 baris pertama).
- Header sama. Baris 2–16 data; baris 21 hanya tabel acuan.
- Baris 17 "Total Jumlah"; 18 "Total Harga"; 19 "Rata-rata Harga Satuan";
  20 "Barang Harga di Atas 100.000".
- Tugas: sama seperti tier 1, dengan 15 barang.
- Brief: "Pagi! Tolong cari harga barang bulan ini ya. Ada 15 barang — Kode
  barang sudah ada, daftar harganya juga. Harga Satuan itu dicari dari tabel
  harga pakai VLOOKUP (atau XLOOKUP kalau mau). Lalu total harga per baris,
  total jumlah, total harga, rata-rata harga satuan, dan jumlah barang yang
  harganya di atas 100.000. Kirim balik sebelum jam 5."
- Cek (100 poin): pembagian poin sama seperti tier 1.

## Tier 3

- 20 permintaan (15 tier 2 + 5 berikutnya).
- Header sama. Baris 2–21 data (tabel acuan berdampingan penuh).
- Baris 22 "Total Jumlah"; 23 "Total Harga"; 24 "Rata-rata Harga Satuan";
  25 "Barang Harga di Atas 100.000".
- Tugas: sama seperti tier 1, dengan 20 barang.
- Brief: "Pagi! Tolong cari harga barang bulan ini ya. Ada 20 barang — Kode
  barang sudah ada, daftar harganya juga. Harga Satuan itu dicari dari tabel
  harga pakai VLOOKUP (atau XLOOKUP kalau mau). Lalu total harga per baris,
  total jumlah, total harga, rata-rata harga satuan, dan jumlah barang yang
  harganya di atas 100.000. Kirim balik sebelum jam 5."
- Cek (100 poin): pembagian poin sama seperti tier 1.

## Catatan pemeriksa

- Evaluator baru `cari` (7.10): membaca kunci dari kolom seed pada baris
  yang sama, mencari kunci itu di kolom acuan (F2:F21), mengembalikan
  nilai dari kolom nilai (G) pada baris yang cocok; bila kunci tidak
  ditemukan, nilai harapan kosong.
- `formula_uses` menerima daftar fungsi — VLOOKUP atau XLOOKUP sama-sama
  lulus (cek memakai `functions: ["VLOOKUP", "XLOOKUP"]`).
- `kali` (7.7) untuk Total Harga per baris: Jumlah (kolom C, data seed)
  dikali Harga Satuan — nilainya dari cek `value_each` cari, bukan dari
  data seed (kolom D kosong di seed).
- `_agregat` (7.8): nilai rujukan didahulukan — Total Harga memakai nilai
  dari cek `value_each` kali, Rata-rata Harga Satuan memakai nilai dari
  cek `value_each` cari.
- Varian data-diubah mengubah NAMA barang (kolom B), bukan kode (kolom A)
  — kode menentukan harga hasil lookup, jadi mengubahnya akan mengubah
  nilai harapan.
