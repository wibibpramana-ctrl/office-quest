# Anggaran Acara — tangga tier

Jenis: `anggaran_acara` (Magang). Aturan cek: `backend/rules/anggaran_acara.json`
(tier 1), `anggaran_acara_t2.json` (tier 2), `anggaran_acara_t3.json` (tier 3).
Lulus bila skor 70 ke atas. Seed sama → 10 item pertama dan Biayanya
sama di semua tier. Biaya selalu kelipatan Rp10.000 (Rp50.000–Rp500.000).
Anggaran total tetap per tier (sel G1, label F1 "Anggaran Acara"):
tier 1 Rp5.000.000, tier 2 Rp8.000.000, tier 3 Rp12.000.000 — angka ini
ditulis juga sebagai `tetap` di penyebut evaluator `bagi` tiap file aturan.

## Tier pemain (berlaku untuk semua jenis)

- Titik awal dari wawancara: pemula → tier 1, menengah → tier 1, mahir → tier 2,
  dilewati/belum wawancara → tier 1 (diputuskan Wibi 29 Nov 2026).
- Tier dari jabatan: Magang → 1, Staff → 2, Senior/Supervisor/Manager/Direktur → 3.
- Tier efektif pemain = yang lebih besar dari keduanya.
- Jatah hint tetap menurut wawancara (5.7: pemula 3, menengah 2, mahir 1),
  bukan menurut tier.

## Tier 1

- 10 item (Nasi Kotak, Bunga Meja, Sewa Aula, Snack Box, Balon Dekorasi,
  Sewa Kursi, Air Mineral, Spanduk, Sewa Sound System, Kopi & Teh).
- Header: Item | Kategori | Biaya (baris 1) + F1 "Anggaran Acara",
  G1 Rp5.000.000. Baris 2–11 data.
- Baris 12 "Total Biaya" (jumlah di kolom C, rumus SUM).
- Baris 13 "Konsumsi", 14 "Dekorasi", 15 "Sewa" (jumlah di kolom C,
  rumus SUMIF dengan kriteria teks).
- Baris 16 "% Konsumsi", 17 "% Dekorasi", 18 "% Sewa" (jumlah di kolom C,
  rumus = total kategori / $G$1, referensi absolut ke sel anggaran).
- Tugas: hitung total biaya, total tiap kategori, dan persen tiap kategori
  dari anggaran total; format kolom Biaya + total sebagai Rupiah, persen
  sebagai persen.
- Skill: SUM, SUMIF, referensi absolut, format mata uang dan persen.
- Brief: "Pagi! Tolong hitung anggaran acara kantor ya. Total biaya, total
  tiap kategori, dan persen tiap kategori dari anggaran total. Anggarannya
  ada di pojok kanan atas file. Kirim balik sebelum jam 5."
- Cek (100 poin): Total Biaya 10, Konsumsi 10, Dekorasi 10, Sewa 10,
  % Konsumsi 10, % Dekorasi 10, % Sewa 10, total memakai SUM 5, total
  kategori memakai SUMIF 5, persen diisi rumus 5, Biaya + total berformat
  Rupiah 5, persen berformat persen 5, tanpa error 5.

## Tier 2

- 15 item (10 tier 1 + Fotografer, Cetak Undangan, Sewa Proyektor,
  Video Dokumentasi, Album Foto). Kategori bertambah: Dokumentasi.
- Header sama, G1 Rp8.000.000. Baris 2–16 data.
- Baris 17 "Total Biaya"; 18 "Konsumsi", 19 "Dekorasi", 20 "Sewa",
  21 "Dokumentasi"; 22 "% Konsumsi", 23 "% Dekorasi", 24 "% Sewa",
  25 "% Dokumentasi".
- Tugas: sama seperti tier 1, dengan 15 item dan 4 kategori.
- Skill baru: SUMIF dengan kategori keempat.
- Brief: "Pagi! Tolong hitung anggaran acara kantor ya. Ada 15 item —
  total biaya, total tiap kategori (Konsumsi, Dekorasi, Sewa,
  Dokumentasi), dan persen tiap kategori dari anggaran total. Kirim
  balik sebelum jam 5."
- Cek (100 poin): Total Biaya 14, tiap total kategori 7 (4 × 7 = 28),
  tiap persen 7 (4 × 7 = 28), total memakai SUM 5, total kategori
  memakai SUMIF 5, persen diisi rumus 5, Biaya + total berformat
  Rupiah 5, persen berformat persen 5, tanpa error 5.

## Tier 3

- 20 item (15 tier 2 + Bensin Antar Jemput, Sewa Bus, Biaya Parkir,
  Buah Potong, Lampu Hias). Kategori bertambah: Transportasi.
- Header sama, G1 Rp12.000.000. Baris 2–21 data.
- Baris 22 "Total Biaya"; 23 "Konsumsi", 24 "Dekorasi", 25 "Sewa",
  26 "Dokumentasi", 27 "Transportasi"; 28 "% Konsumsi", 29 "% Dekorasi",
  30 "% Sewa", 31 "% Dokumentasi", 32 "% Transportasi".
- Tugas: sama seperti tier 1, dengan 20 item dan 5 kategori.
- Skill baru: lima kategori sekaligus.
- Brief: "Pagi! Tolong hitung anggaran acara kantor ya. Ada 20 item —
  total biaya, total tiap kategori, dan persen tiap kategori dari
  anggaran total. Kirim balik sebelum jam 5."
- Cek (100 poin): Total Biaya 10, tiap total kategori 6 (5 × 6 = 30),
  tiap persen 6 (5 × 6 = 30), total memakai SUM 5, total kategori
  memakai SUMIF 5, persen diisi rumus 5, Biaya + total berformat
  Rupiah 5, persen berformat persen 5, tanpa error 5.

## Catatan pemeriksa

- Cek `format_angka` membaca `number_format` sel dari file (pemuatan
  aliran read-only sudah menyediakannya): "mata_uang" lulus bila format
  mengandung "Rp" (mis. `"Rp"#,##0`), "persen" lulus bila mengandung "%"
  (mis. `0.00%`). Template tidak membawa format — pemain harus
  memasangnya sendiri.
- Persen dihitung evaluator `bagi` bentuk bersarang (7.6): pembilang
  `jumlah_kriteria` (SUMIF kategori itu) dibagi penyebut `tetap`
  (anggaran total tier itu). Rumus kanonis di fixture: `=C<total
  kategori>/$G$1` — referensi absolut ke sel anggaran; bila pemain
  menulis `=C13/G1` lalu menyalin ke bawah, G1 bergeser dan nilainya
  salah, jadi cek nilai sekaligus menegakkan referensi absolut.
- Evaluator `jumlah_kriteria` (7.6) menerima dua bentuk "kriteria":
  satu nilai langsung (teks/angka — untuk sel tunggal, mis. pembilang
  `bagi`) atau daftar sejajar sel sasaran (bentuk lama, value_each
  rekap T3).
- Evaluator `bagi` (7.6) menerima dua bentuk: "pembilang"/"penyebut"
  sebagai evaluator bersarang, atau bentuk lama (7.3) "kolom" rujukan
  dibagi "pembagi" tetap.
- Varian data-diubah pada fixture mengubah label kategori pertama
  ("Konsumsi" → "Konsumsi (acara)"), BUKAN label "Total Biaya" —
  baris berlabel "Total..." dilewati `data_diubah`, jadi perubahan di
  sana tidak terdeteksi sebagai `altered`.
