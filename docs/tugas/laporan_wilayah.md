# Laporan Wilayah — tangga tier

Jenis: `laporan_wilayah` (Staff). Aturan cek: `backend/rules/laporan_wilayah.json`
(tier 1), `laporan_wilayah_t2.json` (tier 2), `laporan_wilayah_t3.json` (tier 3).
Lulus bila skor 70 ke atas. Seed sama → 10 baris pertama sama di semua
tier. Lima wilayah (Jakarta, Bandung, Surabaya, Medan, Makassar), tiga
kategori (ATK, Elektronik, Kebersihan), penjualan kelipatan Rp10.000
(Rp100.000–Rp2.000.000). Empat baris pertama tiap tier dipaksa
[(Jakarta, Elektronik), (Surabaya, ATK), (Jakarta, Kebersihan),
(Surabaya, Elektronik)] supaya tiap tier melatih SUMIFS Jakarta dan
Surabaya serta COUNTIFS Elektronik di Jakarta; penjualan baris pertama
dipaksa Rp1.500.000 supaya selalu ada transaksi di atas Rp1.000.000.

Rumus ringkasan (nilai di kolom C):
`Total Penjualan Jakarta = SUMIFS(Penjualan, Wilayah, "Jakarta")`,
`Total Penjualan Surabaya = SUMIFS(Penjualan, Wilayah, "Surabaya")`,
`Transaksi Elektronik di Jakarta = COUNTIFS(Wilayah, "Jakarta", Kategori, "Elektronik")`,
`Total Penjualan = SUM(Penjualan)`, `Rata-rata Penjualan = AVERAGE(Penjualan)`,
`Transaksi di Atas 1.000.000 = COUNTIF(Penjualan, ">1000000")`.

## Tier pemain (berlaku untuk semua jenis)

- Titik awal dari wawancara: pemula → tier 1, menengah → tier 1, mahir → tier 2,
  dilewati/belum wawancara → tier 1 (diputuskan Wibi 29 Nov 2026).
- Tier dari jabatan: Magang → 1, Staff → 2, Senior/Supervisor/Manager/Direktur → 3.
- Tier efektif pemain = yang lebih besar dari keduanya.
- Jatah hint tetap menurut wawancara (5.7: pemula 3, menengah 2, mahir 1),
  bukan menurut tier.

## Tier 1

- 10 transaksi.
- Header: Wilayah | Kategori | Penjualan | Sales (baris 1). Baris 2–11 data;
  kolom D "Sales" hanya label, tidak dipakai aturan mana pun.
- Baris 12 "Total Penjualan Jakarta" (jumlah di kolom C, rumus SUMIFS);
  baris 13 "Total Penjualan Surabaya" (jumlah di kolom C, rumus SUMIFS);
  baris 14 "Transaksi Elektronik di Jakarta" (jumlah di kolom C, rumus COUNTIFS
  dua kriteria); baris 15 "Total Penjualan" (jumlah di kolom C, rumus SUM);
  baris 16 "Rata-rata Penjualan" (rata-rata kolom C, rumus AVERAGE);
  baris 17 "Transaksi di Atas 1.000.000" (jumlah di kolom C, rumus COUNTIF
  dengan kriteria ">1000000").
- Tugas: hitung keenam ringkasan; format Penjualan (C2:C11) sebagai Rupiah.
- Skill: SUMIFS, COUNTIFS.
- Brief: "Pagi! Tolong buatkan laporan penjualan per wilayah ya. Datanya sudah ada
  — total penjualan Jakarta dan Surabaya itu pakai SUMIFS, jumlah transaksi
  Elektronik di Jakarta pakai COUNTIFS, lalu total penjualan, rata-rata penjualan,
  dan jumlah transaksi di atas 1.000.000. Kirim balik sebelum jam 5."
- Cek (100 poin): Total Penjualan Jakarta 20, Total Penjualan Surabaya 20,
  Transaksi Elektronik di Jakarta 10, Total Penjualan 10, Rata-rata Penjualan 10,
  Transaksi di Atas 1.000.000 5, Total per wilayah memakai SUMIFS 5, Transaksi
  Elektronik di Jakarta memakai COUNTIFS 5, Ringkasan diisi rumus 5, Penjualan
  berformat Rupiah 5, tanpa error 5.

## Tier 2

- 15 transaksi (10 tier 1 + 5 berikutnya, data sama untuk 10 baris pertama).
- Header sama. Baris 2–16 data.
- Baris 17 "Total Penjualan Jakarta"; 18 "Total Penjualan Surabaya";
  19 "Transaksi Elektronik di Jakarta"; 20 "Total Penjualan";
  21 "Rata-rata Penjualan"; 22 "Transaksi di Atas 1.000.000".
- Tugas: sama seperti tier 1, dengan 15 transaksi.
- Brief: "Pagi! Tolong buatkan laporan penjualan per wilayah ya. Ada 15 transaksi
  — total penjualan Jakarta dan Surabaya itu pakai SUMIFS, jumlah transaksi
  Elektronik di Jakarta pakai COUNTIFS, lalu total penjualan, rata-rata penjualan,
  dan jumlah transaksi di atas 1.000.000. Kirim balik sebelum jam 5."
- Cek (100 poin): pembagian poin sama seperti tier 1.

## Tier 3

- 20 transaksi (15 tier 2 + 5 berikutnya).
- Header sama. Baris 2–21 data.
- Baris 22 "Total Penjualan Jakarta"; 23 "Total Penjualan Surabaya";
  24 "Transaksi Elektronik di Jakarta"; 25 "Total Penjualan";
  26 "Rata-rata Penjualan"; 27 "Transaksi di Atas 1.000.000".
- Tugas: sama seperti tier 1, dengan 20 transaksi.
- Brief: "Pagi! Tolong buatkan laporan penjualan per wilayah ya. Ada 20 transaksi
  — total penjualan Jakarta dan Surabaya itu pakai SUMIFS, jumlah transaksi
  Elektronik di Jakarta pakai COUNTIFS, lalu total penjualan, rata-rata penjualan,
  dan jumlah transaksi di atas 1.000.000. Kirim balik sebelum jam 5."
- Cek (100 poin): pembagian poin sama seperti tier 1.

## Catatan pemeriksa

- Evaluator baru `hitung_baris_kriteria` (7.11): menghitung baris di range yang
  memenuhi SEMUA pasangan kriteria (teks dibandingkan persis) — ini COUNTIFS.
- SUMIFS memakai evaluator `jumlah_kriteria` yang sudah ada (satu kriteria);
  cek `formula_uses` memaksa fungsi SUMIFS, bukan SUMIF — dan COUNTIFS, bukan
  COUNTIF.
- Varian data-diubah mengubah NAMA sales pertama (kolom D), bukan wilayah /
  kategori / penjualan — ketiganya menentukan nilai harapan ringkasan, jadi
  mengubahnya akan mengubah nilai harapan.
- Validator konten (7.11): kutip lurus di dalam rumus (mis. "Jakarta" di SUMIFS)
  dikecualikan dari cek kutip, seperti kriteria operator — itu sintaks Excel,
  bukan prosa; kutip lurus di prosa tetap gagal.
