# Stok Gudang — tangga tier

Jenis: `stok_gudang` (Magang). Aturan cek: `backend/rules/stok_gudang.json`
(tier 1), `stok_gudang_t2.json` (tier 2), `stok_gudang_t3.json` (tier 3).
Lulus bila skor 70 ke atas. Seed sama → 10 barang pertama dan Stoknya
sama di semua tier. Stok selalu 0–40 tanpa ulang, supaya urutan Stok
tegas (tidak ada dua barang yang Stoknya sama).

## Tier pemain (berlaku untuk semua jenis)

- Titik awal dari wawancara: pemula → tier 1, menengah → tier 1, mahir → tier 2,
  dilewati/belum wawancara → tier 1 (diputuskan Wibi 29 Nov 2026).
- Tier dari jabatan: Magang → 1, Staff → 2, Senior/Supervisor/Manager/Direktur → 3.
- Tier efektif pemain = yang lebih besar dari keduanya.
- Jatah hint tetap menurut wawancara (5.7: pemula 3, menengah 2, mahir 1),
  bukan menurut tier.

## Tier 1

- 10 barang (Kertas A4, Kabel HDMI, Sapu, Pulpen Biru, Mouse, Pel,
  Pensil 2B, Keyboard, Sabun Cuci, Stapler).
- Header: Nama Barang | Kategori | Stok. Baris 2–11 data (Stok 0–40,
  tanpa ulang; tabel sengaja tidak terurut).
- Baris 12 "Habis (Stok 0)", 13 "Menipis (Stok 1-9)", 14 "Aman (Stok 10+)"
  (jumlah di kolom B, rumus COUNTIF).
- Tugas: urutkan tabel berdasarkan Stok dari yang paling sedikit,
  nyalakan Filter, lalu hitung jumlah Habis, Menipis, dan Aman.
- Skill: Urutkan, Filter Otomatis, COUNTIF.
- Brief: "Pagi! Tolong cek stok gudang ya. Urutkan barang dari stok
  paling sedikit, lalu hitung berapa yang habis, menipis, dan aman.
  Kirim balik sebelum jam 5."
- Cek (100 poin): Urutan Stok menaik + baris utuh 35, Habis 15,
  Menipis 15, Aman 15, jumlah memakai COUNTIF 10, filter aktif 5,
  tanpa error 5.

## Tier 2

- 15 barang (10 tier 1 + Baterai AA, Deterjen, Map Plastik, Lampu LED,
  Ember).
- Header sama. Baris 2–16 data.
- Baris 17 "ATK", 18 "Elektronik", 19 "Kebersihan" (jumlah di kolom B,
  rumus COUNTIF dengan kriteria teks).
- Tugas: urutkan tabel berdasarkan Stok dari yang paling BANYAK,
  nyalakan Filter, lalu hitung jumlah barang tiap kategori.
- Skill baru: COUNTIF dengan kriteria teks.
- Brief: "Pagi! Tolong cek stok gudang ya. Ada 15 barang — urutkan dari
  stok paling BANYAK, lalu hitung jumlah barang tiap kategori (ATK,
  Elektronik, Kebersihan). Kirim balik sebelum jam 5."
- Cek (100 poin): Urutan Stok menurun + baris utuh 35, ATK 15,
  Elektronik 15, Kebersihan 15, jumlah memakai COUNTIF 10,
  filter aktif 5, tanpa error 5.

## Tier 3

- 20 barang (15 tier 2 + Gunting, Stopkontak, Kemoceng, Penggaris,
  Tinta Printer).
- Header sama. Baris 2–21 data.
- Baris 22 "Habis (Stok 0)", 23 "Menipis (Stok 1-9)", 24 "Aman (Stok 10+)",
  25 "ATK", 26 "Elektronik", 27 "Kebersihan" (jumlah di kolom B).
- Tugas: urutkan tabel berdasarkan Nama Barang A sampai Z, nyalakan
  Filter, lalu hitung jumlah Habis, Menipis, dan Aman, serta jumlah
  tiap kategori.
- Skill baru: urutan teks (A–Z).
- Brief: "Pagi! Tolong cek stok gudang ya. Ada 20 barang — urutkan
  berdasarkan Nama Barang A sampai Z, lalu hitung jumlah barang Habis,
  Menipis, dan Aman, serta jumlah tiap kategori. Kirim balik sebelum
  jam 5."
- Cek (100 poin): Urutan Nama A–Z + baris utuh 25, Habis 10, Menipis 10,
  Aman 10, ATK 10, Elektronik 10, Kebersihan 10, jumlah memakai
  COUNTIF 5, filter aktif 5, tanpa error 5.

## Catatan pemeriksa

- Cek `urutan` memeriksa dua hal: kolom kunci terurut pada arah yang
  diminta DAN tiap baris tetap utuh (multiset baris file sama dengan
  multiset baris referensi) — mengurutkan satu kolom saja gagal.
- Cek `filter_aktif` membaca `ws.auto_filter.ref` dari file (pemuatan
  non-aliran, hanya bila aturan memakai cek ini); rentang filter harus
  mencakup tabel.
- Menipis (1–9) dihitung sebagai COUNTIF "<10" dikurangi COUNTIF "=0"
  (evaluator `kurang` atas dua `hitung_bersyarat`).
