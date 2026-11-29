# Penilaian Magang — tangga tier

Jenis: `penilaian_magang` (Magang). Aturan cek:
`backend/rules/penilaian_magang.json` (tier 1), `penilaian_magang_t2.json`
(tier 2), `penilaian_magang_t3.json` (tier 3). Lulus bila skor 70 ke atas.
Seed sama → 10 peserta pertama dan nilai Teori/Praktiknya sama di semua
tier (kecuali baris paksa, yang berbeda tiap tier karena ambangnya berbeda).

## Tier pemain (berlaku untuk semua jenis)

- Titik awal dari wawancara: pemula → tier 1, menengah → tier 1, mahir → tier 2,
  dilewati/belum wawancara → tier 1 (diputuskan Wibi 29 Nov 2026).
- Tier dari jabatan: Magang → 1, Staff → 2, Senior/Supervisor/Manager/Direktur → 3.
- Tier efektif pemain = yang lebih besar dari keduanya.
- Jatah hint tetap menurut wawancara (5.7: pemula 3, menengah 2, mahir 1),
  bukan menurut tier.

## Tier 1

- 10 peserta (Arif, Bunga, Candra, Dina, Fajar, Gita, Hendra, Intan, Kartika,
  Lukman).
- Header: Nama | Nilai Teori | Nilai Praktik | Rata-rata | Keterangan.
  Baris 2–11 nilai Teori/Praktik bilangan bulat 50–100, Rata-rata dan
  Keterangan kosong. Tepat satu peserta rata-ratanya 75 (batas Lulus).
- Keterangan = IF(Rata-rata >= 75, "Lulus", "Remedial").
- Skill: AVERAGE, IF.
- Brief: "Tolong nilai anak magang. Hitung rata-rata teori dan praktik,
  lalu beri keterangan Lulus jika 75 ke atas, selain itu Remedial."
- Cek (100 poin): Rata-rata 25, Rata-rata rumus AVERAGE 10, Keterangan 35,
  Keterangan rumus IF 20, tanpa error 10.

## Tier 2

- 15 peserta (10 tier 1 + Maya, Nadia, Oscar, Prita, Rudi).
- Header: Nama | Nilai Teori | Nilai Praktik | Rata-rata | Keterangan |
  Nilai Akhir. Baris 2–16.
- Nilai Akhir = Teori × 40% + Praktik × 60%. Keterangan =
  IF(Nilai Akhir >= 75, "Lulus", "Remedial"). Tepat satu peserta Nilai
  Akhirnya 75 (batas Lulus).
- Skill baru: bobot (Nilai Akhir).
- Brief: "Tolong nilai anak magang. Ada 15 peserta — hitung rata-rata dan
  nilai akhir (Teori 40%, Praktik 60%), lalu beri keterangan Lulus jika
  nilai akhir 75 ke atas, selain itu Remedial."
- Cek (100 poin): Rata-rata 15, Rata-rata rumus AVERAGE 10, Nilai Akhir 20,
  Nilai Akhir rumus 10, Keterangan 20, Keterangan rumus IF 10, tanpa error 15.

## Tier 3

- 20 peserta (15 tier 2 + Sinta, Tania, Umar, Vina, Yoga).
- Header: Nama | Nilai Teori | Nilai Praktik | Nilai Tugas | Rata-rata |
  Nilai Akhir | Keterangan. Baris 2–21 nilai Teori/Praktik/Tugas 50–100.
- Nilai Akhir = Teori × 30% + Praktik × 50% + Tugas × 20%. Keterangan =
  IF(Nilai Akhir >= 75, "Lulus", "Remedial"). Tepat satu peserta Nilai
  Akhirnya 75 (batas Lulus).
- Skill baru: bobot tiga komponen.
- Brief: "Tolong nilai anak magang. Ada 20 peserta dan tiga komponen —
  hitung rata-rata dan nilai akhir (Teori 30%, Praktik 50%, Tugas 20%),
  lalu beri keterangan Lulus jika nilai akhir 75 ke atas, selain itu Remedial."
- Cek (100 poin): Rata-rata 15, Rata-rata rumus AVERAGE 10, Nilai Akhir 20,
  Nilai Akhir rumus 10, Keterangan 20, Keterangan rumus IF 10, tanpa error 15.
