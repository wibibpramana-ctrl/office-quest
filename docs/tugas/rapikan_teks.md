# Rapikan Teks — tangga tier

Jenis: `rapikan_teks` (Staff). Aturan cek: `backend/rules/rapikan_teks.json`
(tier 1), `rapikan_teks_t2.json` (tier 2), `rapikan_teks_t3.json` (tier 3).
Lulus bila skor 70 ke atas. Seed sama → 10 baris pertama sama di semua
tier. Nama depan dari 10 nama, nama belakang dari 10 nama; gaya berantakan
diundi per baris (huruf acak besar-kecil + spasi depan/belakang 0–2 +
spasi tengah 1–3). Empat baris pertama tiap tier dipaksa berantakan dengan
pola berbeda: "andi   prasetyo" (huruf kecil + spasi ganda),
"BUDI SANTOSO" (kapital semua), "  citra lestari  " (spasi depan-belakang),
" dEwI  aNgGrAiNi" (campur aduk + spasi) — supaya tiap tier melatih keempat
pola.

Rumus jawaban (per baris, nilai di kolom B–E):
`Nama Rapi = PROPER(TRIM(Nama Berantakan))`,
`Nama Depan = LEFT(Nama Rapi, FIND(" ", Nama Rapi)-1)`,
`Nama Belakang = RIGHT(Nama Rapi, LEN(Nama Rapi)-FIND(" ", Nama Rapi))`,
`Sapaan = CONCAT("Halo, ", Nama Depan)`.
Tidak ada baris ringkasan dan tidak ada cek format angka — semua jawaban
teks per baris.

## Tier pemain (berlaku untuk semua jenis)

- Titik awal dari wawancara: pemula → tier 1, menengah → tier 1, mahir → tier 2,
  dilewati/belum wawancara → tier 1 (diputuskan Wibi 29 Nov 2026).
- Tier dari jabatan: Magang → 1, Staff → 2, Senior/Supervisor/Manager/Direktur → 3.
- Tier efektif pemain = yang lebih besar dari keduanya.
- Jatah hint tetap menurut wawancara (5.7: pemula 3, menengah 2, mahir 1),
  bukan menurut tier.

## Tier 1

- 10 nama.
- Header: Nama Berantakan | Nama Rapi | Nama Depan | Nama Belakang | Sapaan
  (baris 1). Baris 2–11 data; kolom A "Nama Berantakan" data seed.
- Tugas: isi B–E tiap baris dengan rumus di atas.
- Skill: TRIM, PROPER, LEFT, RIGHT.
- Brief: "Pagi! Tolong rapikan daftar nama ini ya. Namanya berantakan —
  huruf besar-kecilnya acak dan spasinya ke mana-mana. Nama Rapi itu TRIM
  dulu baru PROPER, Nama Depan pakai LEFT, Nama Belakang pakai RIGHT, lalu
  Sapaannya digabung dari nama depan. Kirim balik sebelum jam 5."
- Cek (100 poin): Nama Rapi 20, Nama Depan 20, Nama Belakang 20, Sapaan 15,
  Nama Rapi memakai PROPER/TRIM 5, Nama Depan memakai LEFT 5, Nama Belakang
  memakai RIGHT 5, Jawaban diisi rumus 5, tanpa error 5.

## Tier 2

- 15 nama (10 tier 1 + 5 berikutnya, data sama untuk 10 baris pertama).
- Header sama. Baris 2–16 data.
- Tugas: sama seperti tier 1, dengan 15 nama.
- Brief: "Pagi! Tolong rapikan daftar nama ini ya. Ada 15 nama — huruf
  besar-kecilnya acak dan spasinya ke mana-mana. Nama Rapi itu TRIM dulu
  baru PROPER, Nama Depan pakai LEFT, Nama Belakang pakai RIGHT, lalu
  Sapaannya digabung dari nama depan. Kirim balik sebelum jam 5."
- Cek (100 poin): pembagian poin sama seperti tier 1.

## Tier 3

- 20 nama (15 tier 2 + 5 berikutnya).
- Header sama. Baris 2–21 data.
- Tugas: sama seperti tier 1, dengan 20 nama.
- Brief: "Pagi! Tolong rapikan daftar nama ini ya. Ada 20 nama — huruf
  besar-kecilnya acak dan spasinya ke mana-mana. Nama Rapi itu TRIM dulu
  baru PROPER, Nama Depan pakai LEFT, Nama Belakang pakai RIGHT, lalu
  Sapaannya digabung dari nama depan. Kirim balik sebelum jam 5."
- Cek (100 poin): pembagian poin sama seperti tier 1.

## Catatan pemeriksa

- Evaluator baru `teks` (7.12): membersihkan teks seed kolom A seperti TRIM +
  PROPER Excel, lalu bentuk "depan"/"belakang"/"sapaan" diambil dari nama
  rapi itu — selalu dari teks seed, bukan dari sel jawaban lain, supaya tiap
  sel dinilai sendiri terhadap kebenaran.
- Cek `value_each` sudah mendukung harapan teks (penilaian_magang memakai
  pola yang sama untuk Status Lulus/Remedial); cek `value` tunggal tidak
  dipakai karena perbandingannya hanya angka.
- Varian data-diubah menambah SATU spasi di akhir A2 — TRIM membuangnya,
  jadi semua harapan tetap sama dan skor tetap 100 (kode "altered" saja).
- Varian manual mendapat kode kosong: ketikan teks tidak menandai "hard"
  (tag itu hanya untuk angka yang diketik) — skornya tetap 80 karena empat
  cek rumus gagal.
