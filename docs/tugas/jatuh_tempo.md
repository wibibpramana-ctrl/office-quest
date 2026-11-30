# Jatuh Tempo — tangga tier

Jenis: `jatuh_tempo` (Staff). Aturan cek: `backend/rules/jatuh_tempo.json`
(tier 1), `jatuh_tempo_t2.json` (tier 2), `jatuh_tempo_t3.json` (tier 3).
Lulus bila skor 70 ke atas. Seed sama → 10 baris pertama sama di semua
tier. Tahun selalu 2026, bulan 1–12, tanggal 1–28 (dibatasi 1–28 supaya
EDATE tidak pernah menjepit hari — semua bulan punya tanggal 1–28),
tempo 1–3 bulan. Empat baris pertama tiap tier dipaksa: (Jan, 15, 1),
(Feb, 28, 1), (Des, 10, 2 — melewati tahun), (Jun, 1, 3). "Tanggal acuan"
TETAP: semua tanggal terbit dan tempo tertulis di data — tidak ada
TODAY() — supaya harapan selalu sama dari seed mana pun.

Rumus jawaban (per baris, nilai di kolom F–H):
`Tanggal Terbit = DATE(Tahun, Bulan, Tanggal)`,
`Jatuh Tempo = EDATE(Tanggal Terbit, Tempo (Bulan))`,
`Hari Kerja = NETWORKDAYS(Tanggal Terbit, Jatuh Tempo)`.
Baris ringkasan (label "Total Hari Kerja" di kolom A, nilai di kolom H):
`Total Hari Kerja = SUM(Hari Kerja)`.

## Tier pemain (berlaku untuk semua jenis)

- Titik awal dari wawancara: pemula → tier 1, menengah → tier 1, mahir → tier 2,
  dilewati/belum wawancara → tier 1 (diputuskan Wibi 29 Nov 2026).
- Tier dari jabatan: Magang → 1, Staff → 2, Senior/Supervisor/Manager/Direktur → 3.
- Tier efektif pemain = yang lebih besar dari keduanya.
- Jatah hint tetap menurut wawancara (5.7: pemula 3, menengah 2, mahir 1),
  bukan menurut tier.

## Tier 1

- 10 tagihan.
- Header: Tagihan | Tahun | Bulan | Tanggal | Tempo (Bulan) |
  Tanggal Terbit | Jatuh Tempo | Hari Kerja (baris 1). Baris 2–11 data;
  kolom A–E data seed.
- Baris 12 "Total Hari Kerja" (label di kolom A, nilai di kolom H).
- Tugas: isi F–H tiap baris dengan rumus di atas; isi H12 dengan SUM;
  format F–G sebagai tanggal.
- Skill: DATE, EDATE, NETWORKDAYS.
- Brief: "Pagi! Tolong hitung tanggal jatuh tempo tagihan ini ya. Tanggal
  Terbit itu dibangun dari Tahun, Bulan, dan Tanggal pakai DATE, Jatuh
  Tempo-nya EDATE dari Tanggal Terbit ditambah Tempo (Bulan), lalu Hari
  Kerja-nya NETWORKDAYS dari Tanggal Terbit sampai Jatuh Tempo. Terakhir,
  Total Hari Kerja di baris bawah. Kirim balik sebelum jam 5."
- Cek (100 poin): Tanggal Terbit 20, Jatuh Tempo 20, Hari Kerja 20,
  Total Hari Kerja 10, Tanggal Terbit memakai DATE 5, Jatuh Tempo memakai
  EDATE 5, Hari Kerja memakai NETWORKDAYS 5, Jawaban diisi rumus 5,
  Tanggal berformat tanggal 5, tanpa error 5.

## Tier 2

- 15 tagihan (10 tier 1 + 5 berikutnya, data sama untuk 10 baris pertama).
- Header sama. Baris 2–16 data; baris 17 "Total Hari Kerja".
- Tugas: sama seperti tier 1, dengan 15 tagihan.
- Brief: "Pagi! Tolong hitung tanggal jatuh tempo tagihan ini ya. Ada 15
  tagihan — Tanggal Terbit itu dibangun dari Tahun, Bulan, dan Tanggal
  pakai DATE, Jatuh Tempo-nya EDATE dari Tanggal Terbit ditambah Tempo
  (Bulan), lalu Hari Kerja-nya NETWORKDAYS dari Tanggal Terbit sampai
  Jatuh Tempo. Terakhir, Total Hari Kerja di baris bawah. Kirim balik
  sebelum jam 5."
- Cek (100 poin): pembagian poin sama seperti tier 1.

## Tier 3

- 20 tagihan (15 tier 2 + 5 berikutnya).
- Header sama. Baris 2–21 data; baris 22 "Total Hari Kerja".
- Tugas: sama seperti tier 1, dengan 20 tagihan.
- Brief: "Pagi! Tolong hitung tanggal jatuh tempo tagihan ini ya. Ada 20
  tagihan — Tanggal Terbit itu dibangun dari Tahun, Bulan, dan Tanggal
  pakai DATE, Jatuh Tempo-nya EDATE dari Tanggal Terbit ditambah Tempo
  (Bulan), lalu Hari Kerja-nya NETWORKDAYS dari Tanggal Terbit sampai
  Jatuh Tempo. Terakhir, Total Hari Kerja di baris bawah. Kirim balik
  sebelum jam 5."
- Cek (100 poin): pembagian poin sama seperti tier 1.

## Catatan pemeriksa

- Evaluator baru `tanggal` (7.13): bentuk "gabung" (DATE dari kolom
  tahun/bulan/tanggal seed), "edate" (EDATE: tanggal rujukan + kolom tempo
  seed), "kerja" (NETWORKDAYS antara dua tanggal rujukan). Tanggal
  diwakili nomor seri Excel (hari sejak 1899-12-30); "edate"/"kerja"
  membaca tanggal jawaban (F/G) lewat rujukan, seperti kali/bagi 7.7/7.8.
- `nilai_cache_angka` kini mengubah sel datetime (openpyxl data_only)
  jadi nomor seri (7.13): tanpa ini, sel tanggal berformat tanggal
  terbaca kosong dan jawaban benar gagal. `sel_berisi_angka` juga
  menghitung datetime sebagai angka.
- Cek `format_angka` bentuk baru "tanggal": format mengandung token
  tanggal ("y" atau "d" sesudah membuang teks dalam kutip).
- Varian data-diubah mengubah label INV-001 (kolom A) — kolom itu tidak
  menentukan harapan apa pun, jadi jawaban tetap benar.
