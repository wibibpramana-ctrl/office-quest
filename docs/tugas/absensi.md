# Absensi Karyawan — tangga tier

Jenis: `absensi` (Magang). Aturan cek: `backend/rules/absensi.json` (tier 1),
`absensi_t2.json` (tier 2), `absensi_t3.json` (tier 3). Lulus bila skor 70
ke atas. Seed sama → 10 karyawan pertama dan 5 hari pertama sama di semua
tier.

## Tier pemain (berlaku untuk semua jenis)

- Titik awal dari wawancara: pemula → tier 1, menengah → tier 1, mahir → tier 2,
  dilewati/belum wawancara → tier 1 (diputuskan Wibi 29 Nov 2026).
- Tier dari jabatan: Magang → 1, Staff → 2, Senior/Supervisor/Manager/Direktur → 3.
- Tier efektif pemain = yang lebih besar dari keduanya.
- Jatah hint tetap menurut wawancara (5.7: pemula 3, menengah 2, mahir 1),
  bukan menurut tier.

## Tier 1

- 10 karyawan (Andi, Budi, Citra, Dewi, Eko, Fitri, Gilang, Hana, Irfan, Joko).
- Header: Nama | Senin | Selasa | Rabu | Kamis | Jumat | Hadir | Izin | Alfa.
  Baris 2–11 status H/I/A (H 70%, I 20%, A 10%), kolom Hadir/Izin/Alfa kosong.
- Baris 12 "Total".
- Skill: COUNTIF, SUM.
- Brief: "Bu Wati dari HRD minta rekap absensi minggu ini. Hitung hadir,
  izin, dan alfa tiap karyawan, lalu totalnya di bawah."
- Cek (100 poin): Jumlah H/I/A 45, Jumlah rumus COUNTIF 25, Total di bawah 15,
  Total rumus SUM 5, tanpa error 10.

## Tier 2

- 15 karyawan (10 tier 1 + Lina, Made, Nina, Oka, Putri).
- Header: Nama | Senin | Selasa | Rabu | Kamis | Jumat | Hadir | Izin | Alfa |
  Terlambat. Baris 2–16 status H/I/A/T (H 60%, I 15%, A 10%, T 15%).
- Baris 17 "Total".
- Skill: COUNTIF (4 kriteria).
- Brief: "Bu Wati dari HRD minta rekap absensi minggu ini. Ada 15 karyawan
  dan status baru: Terlambat. Hitung hadir, izin, alfa, dan terlambat tiap
  karyawan, lalu totalnya di bawah."
- Cek (100 poin): Jumlah H/I/A/T 45, Jumlah rumus COUNTIF 25, Total di bawah 15,
  Total rumus SUM 5, tanpa error 10.

## Tier 3

- 20 karyawan (15 tier 2 + Rina, Sari, Tono, Udin, Wati).
- Header: Nama | Senin 1 | Selasa 1 | Rabu 1 | Kamis 1 | Jumat 1 |
  Senin 2 | Selasa 2 | Rabu 2 | Kamis 2 | Jumat 2 | Hadir | Izin | Alfa |
  Terlambat | Kehadiran %. Baris 2–21 status H/I/A/T selama 10 hari kerja.
- Kehadiran % = Hadir / 10. Baris 22 "Total" (jumlah Hadir/Izin/Alfa/
  Terlambat + rata-rata Kehadiran %).
- Skill baru: COUNTIF (10 kolom), persen (Kehadiran %).
- Brief: "Bu Wati dari HRD minta rekap absensi dua minggu ini. Ada 20
  karyawan, 10 hari kerja, dan status Terlambat. Hitung hadir, izin, alfa,
  dan terlambat, lalu persentase kehadiran tiap karyawan dan totalnya
  di bawah."
- Cek (100 poin): Jumlah H/I/A/T 35, Jumlah rumus COUNTIF 15,
  Kehadiran % 15, Kehadiran % rumus 5, Total di bawah 10, Total rumus SUM 5,
  Rata-rata Kehadiran % 5, Rata-rata rumus AVERAGE 5, tanpa error 5.
