# Harga Jual — tangga tier

Jenis: `harga_jual` (Magang). Aturan cek: `backend/rules/harga_jual.json`
(tier 1), `harga_jual_t2.json` (tier 2), `harga_jual_t3.json` (tier 3).
Lulus bila skor 70 ke atas. Seed sama → 10 produk pertama dan
Pokok/Markupnya sama di semua tier. Harga Pokok selalu kelipatan
Rp1.000 (Rp20.000–Rp499.000); Markup % dari daftar 10%, 12%, 18%,
20%, 22%, 28%, 30%, 40%, 50%. Empat baris pertama tiap tier dipaksa
markup 10%, 20%, 30%, 12% supaya tiap tier melatih batas hitungan
(30%) dan ROUND yang benar-benar mengubah nilai (12%).

Rumus harga jual (markup dari harga pokok, dibulatkan ke ratusan
terdekat): `Harga Jual = ROUND(Harga Pokok*(1+Markup %), -2)`.

## Tier pemain (berlaku untuk semua jenis)

- Titik awal dari wawancara: pemula → tier 1, menengah → tier 1, mahir → tier 2,
  dilewati/belum wawancara → tier 1 (diputuskan Wibi 29 Nov 2026).
- Tier dari jabatan: Magang → 1, Staff → 2, Senior/Supervisor/Manager/Direktur → 3.
- Tier efektif pemain = yang lebih besar dari keduanya.
- Jatah hint tetap menurut wawancara (5.7: pemula 3, menengah 2, mahir 1),
  bukan menurut tier.

## Tier 1

- 10 produk (Buku Catatan A5, Pulpen Gel, Stapler, Kertas A4, Tas Ransel,
  Botol Minum, Mug Keramik, Kaos Polos, Topi, Payung Lipat).
- Header: Nama Produk | Harga Pokok | Markup % | Harga Jual (baris 1).
  Baris 2–11 data.
- Kolom D "Harga Jual" (rumus ROUND dari kolom B dan C).
- Baris 12 "Total Harga Pokok" (jumlah di kolom B, rumus SUM);
  baris 13 "Total Harga Jual" (jumlah di kolom D, rumus SUM);
  baris 14 "Rata-rata Markup %" (rata-rata kolom C, rumus AVERAGE);
  baris 15 "Produk Markup 30% ke atas" (jumlah di kolom C, rumus COUNTIF
  dengan kriteria ">=0,3").
- Tugas: hitung Harga Jual dengan ROUND, keempat ringkasan; format Harga
  Pokok dan Harga Jual sebagai Rupiah, Markup % sebagai persen.
- Skill: Margin dan markup, ROUND.
- Brief: "Pagi! Tolong tentukan harga jual produk bulan ini ya. Harga Pokok
  sudah ada, Markup % juga — Harga Jual itu Harga Pokok dikali (1 + Markup %),
  dibulatkan ke ratusan terdekat pakai ROUND. Lalu total harga pokok, total
  harga jual, rata-rata markup, dan jumlah produk yang markup-nya 30% ke atas.
  Kirim balik sebelum jam 5."
- Cek (100 poin): Harga Jual 30, Total Harga Pokok 10, Total Harga Jual 15,
  Rata-rata Markup % 10, Produk Markup 30% ke atas 5,
  Harga Jual memakai ROUND 5, Harga Jual diisi rumus 5, Harga Pokok berformat
  Rupiah 5, Markup % berformat persen 5, Harga Jual berformat Rupiah 5,
  tanpa error 5.

## Tier 2

- 15 produk (10 tier 1 + Jam Dinding, Lampu Meja, Mouse, Keyboard,
  Flashdisk 32GB).
- Header sama. Baris 2–16 data.
- Baris 17 "Total Harga Pokok"; 18 "Total Harga Jual"; 19 "Rata-rata Markup %";
  20 "Produk Markup 30% ke atas".
- Tugas: sama seperti tier 1, dengan 15 produk.
- Brief: "Pagi! Tolong tentukan harga jual produk bulan ini ya. Ada 15 produk —
  Harga Pokok sudah ada, Markup % juga. Harga Jual itu Harga Pokok dikali
  (1 + Markup %), dibulatkan ke ratusan terdekat pakai ROUND. Lalu total harga
  pokok, total harga jual, rata-rata markup, dan jumlah produk yang markup-nya
  30% ke atas. Kirim balik sebelum jam 5."
- Cek (100 poin): pembagian poin sama seperti tier 1.

## Tier 3

- 20 produk (15 tier 2 + Powerbank, Earphone, Tas Selempang, Dompet Kulit,
  Gantungan Kunci).
- Header sama. Baris 2–21 data.
- Baris 22 "Total Harga Pokok"; 23 "Total Harga Jual"; 24 "Rata-rata Markup %";
  25 "Produk Markup 30% ke atas".
- Tugas: sama seperti tier 1, dengan 20 produk.
- Brief: "Pagi! Tolong tentukan harga jual produk bulan ini ya. Ada 20 produk —
  Harga Pokok sudah ada, Markup % juga. Harga Jual itu Harga Pokok dikali
  (1 + Markup %), dibulatkan ke ratusan terdekat pakai ROUND. Lalu total harga
  pokok, total harga jual, rata-rata markup, dan jumlah produk yang markup-nya
  30% ke atas. Kirim balik sebelum jam 5."
- Cek (100 poin): pembagian poin sama seperti tier 1.

## Catatan pemeriksa

- Evaluator baru `jual` (7.9): menghitung Harga Jual dari kolom Harga Pokok
  dan Markup % pada baris yang sama — `ROUND(pokok*(1+markup), pembulatan)`
  dengan Decimal (setengah menjauh dari nol, seperti ROUND Excel).
- ROUND tidak pernah jatuh tepat di batas .5: Harga Pokok kelipatan Rp1.000
  dan markup dari daftar di atas membuat `pokok*(1+markup) mod 100` tidak
  pernah 50 (dibuktikan uji numerik atas semua kombinasi), jadi pembulatan
  biner Excel dan desimal eksak selalu sepakat. ROUND mengubah nilai pada
  36% kombinasi — tanpanya jawaban tetap salah di baris-baris itu.
- `_agregat` (7.8): nilai rujukan didahulukan — Total Harga Jual memakai nilai
  dari cek `value_each` jual, bukan B*C mentah dari seed.
- Margin vs markup: tugas ini memakai markup (dari harga pokok). Margin
  (dari harga jual) hanya disebut di trik Dito supaya pemain tidak tertukar
  rumusnya.
