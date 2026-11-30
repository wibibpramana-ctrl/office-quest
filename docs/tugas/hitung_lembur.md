# Hitung Lembur — tangga tier

Jenis: `hitung_lembur` (Magang). Aturan cek: `backend/rules/hitung_lembur.json`
(tier 1), `hitung_lembur_t2.json` (tier 2), `hitung_lembur_t3.json` (tier 3).
Lulus bila skor 70 ke atas. Seed sama → 10 karyawan pertama dan Jam/Tarifnya
sama di semua tier. Jam Lembur selalu bilangan bulat 0–8 jam; Upah per Jam
selalu kelipatan Rp5.000 (Rp10.000–Rp50.000). Empat baris pertama tiap tier
dipaksa mewakili semua cabang rumus (0 jam, 1 jam, 2 jam, 6 jam) supaya tiap
tier melatih semua cabang IF dan hitungan ringkasan.

Aturan upah lembur (jam pertama 1,5x upah per jam; jam berikutnya 2x):
`Upah = IF(Jam<=1, Jam*Tarif*1,5, Tarif*1,5+(Jam-1)*Tarif*2)`.

## Tier pemain (berlaku untuk semua jenis)

- Titik awal dari wawancara: pemula → tier 1, menengah → tier 1, mahir → tier 2,
  dilewati/belum wawancara → tier 1 (diputuskan Wibi 29 Nov 2026).
- Tier dari jabatan: Magang → 1, Staff → 2, Senior/Supervisor/Manager/Direktur → 3.
- Tier efektif pemain = yang lebih besar dari keduanya.
- Jatah hint tetap menurut wawancara (5.7: pemula 3, menengah 2, mahir 1),
  bukan menurut tier.

## Tier 1

- 10 karyawan (Agus, Bambang, Candra, Dedi, Endang, Fajar, Galih, Heru, Irfan, Johan).
- Header: Nama Karyawan | Jam Lembur | Upah per Jam | Upah Lembur (baris 1).
  Baris 2–11 data.
- Kolom D "Upah Lembur" (rumus IF dari kolom B dan C).
- Baris 12 "Total Jam Lembur" (jumlah di kolom B, rumus SUM);
  baris 13 "Total Upah Lembur" (jumlah di kolom D, rumus SUM);
  baris 14 "Rata-rata Upah Lembur" (rata-rata kolom D, rumus AVERAGE);
  baris 15 "Karyawan Lembur di Atas 4 Jam" (jumlah di kolom B, rumus COUNTIF
  dengan kriteria ">4").
- Tugas: hitung Upah Lembur dengan IF, keempat ringkasan; format Upah per Jam
  dan Upah Lembur sebagai Rupiah.
- Skill: Perkalian, IF, SUM.
- Brief: "Pagi! Tolong hitung upah lembur bulan ini ya. Jam pertama 1,5x upah
  per jam, jam berikutnya 2x. Pakai IF untuk Upah Lembur, lalu total jam, total
  upah, rata-rata upah, dan jumlah karyawan yang lemburnya di atas 4 jam.
  Kirim balik sebelum jam 5."
- Cek (100 poin): Upah Lembur 30, Total Jam Lembur 15, Total Upah Lembur 15,
  Rata-rata Upah Lembur 10, Karyawan Lembur di Atas 4 Jam 5,
  Upah Lembur memakai IF 5, Upah Lembur diisi rumus 5, Upah per Jam berformat
  Rupiah 5, Upah Lembur berformat Rupiah 5, tanpa error 5.

## Tier 2

- 15 karyawan (10 tier 1 + Kartika, Lina, Maya, Nugroho, Ratna).
- Header sama. Baris 2–16 data.
- Baris 17 "Total Jam Lembur"; 18 "Total Upah Lembur"; 19 "Rata-rata Upah Lembur";
  20 "Karyawan Lembur di Atas 4 Jam".
- Tugas: sama seperti tier 1, dengan 15 karyawan.
- Brief: "Pagi! Tolong hitung upah lembur bulan ini ya. Ada 15 karyawan — jam
  pertama 1,5x upah per jam, jam berikutnya 2x. Pakai IF untuk Upah Lembur, lalu
  total jam, total upah, rata-rata upah, dan jumlah karyawan yang lemburnya di
  atas 4 jam. Kirim balik sebelum jam 5."
- Cek (100 poin): pembagian poin sama seperti tier 1.

## Tier 3

- 20 karyawan (15 tier 2 + Slamet, Tania, Usman, Vera, Wahyu).
- Header sama. Baris 2–21 data.
- Baris 22 "Total Jam Lembur"; 23 "Total Upah Lembur"; 24 "Rata-rata Upah Lembur";
  25 "Karyawan Lembur di Atas 4 Jam".
- Tugas: sama seperti tier 1, dengan 20 karyawan.
- Brief: "Pagi! Tolong hitung upah lembur bulan ini ya. Ada 20 karyawan — jam
  pertama 1,5x upah per jam, jam berikutnya 2x. Pakai IF untuk Upah Lembur, lalu
  total jam, total upah, rata-rata upah, dan jumlah karyawan yang lemburnya di
  atas 4 jam. Kirim balik sebelum jam 5."
- Cek (100 poin): pembagian poin sama seperti tier 1.

## Catatan pemeriksa

- Evaluator baru `lembur` (7.8): menghitung Upah Lembur dari kolom Jam dan
  Tarif pada baris yang sama (jam pertama `kali_awal`, sisanya `kali_lanjut`).
- `_agregat` (7.8): nilai rujukan didahulukan — Total dan Rata-rata Upah Lembur
  memakai nilai dari cek `value_each` lembur, bukan B*C mentah dari seed.
  Untuk semua jenis lama hasilnya sama seperti dulu (dibuktikan regresi
  backend: 90 fixture lama tetap lolos).
