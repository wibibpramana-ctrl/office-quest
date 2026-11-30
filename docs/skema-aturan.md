# Skema Aturan Cek (Tahap 2, Langkah 2.1)

Dokumen ini merancang format file aturan cek di `backend/rules/` — tempat semua
aturan penilaian pindah dari `index.html` (DATA_TUGAS `checks`). Tujuannya:
aturan bisa dibaca dan diubah tanpa menyentuh kode, dan backend Python bisa
menilai file .xlsx dengan aturan yang sama persis seperti pemeriksa browser.

- **Format:** JSON, UTF-8, tanpa komentar. Satu file per jenis tugas:
  `backend/rules/<tugas>.json` (mis. `backend/rules/rekap_penjualan.json`).
- **Prinsip (dari rencana §10):** nilai harapan dihitung oleh **evaluator
  bernama** di kode backend, bukan ekspresi teks yang dieksekusi. Ekspresi teks
  seperti `avg(B,C)` diganti nama evaluator ditambah parameter (lihat §4).
- **Toleransi angka 0,01.** Nilai sel dibaca dari cache file (`.v` SheetJS),
  rumus dibaca dari teks rumus (`.f`). Hanya `.xlsx`. Rumus dan makro tidak
  pernah dijalankan di server.
- **Menilai hasil, bukan cara:** beberapa fungsi setara bisa diterima bila
  ditetapkan di aturan (mis. `SUM` atau `SUBTOTAL` untuk penjumlahan).
- **Validasi:** satu aturan contoh di §7 lolos validasi skema ini.

## 1. Format file aturan

| Field | Jenis | Wajib | Keterangan |
|---|---|---|---|
| `tugas` | string | Ya | Id jenis tugas, sama dengan nama file (tanpa `.json`) |
| `sheet` | string | Ya | Nama sheet yang diperiksa (Tahap 1: `"Data"`) |
| `pass` | number | Ya | Batas lulus (Tahap 1: `70`) |
| `checks` | array objek | Ya | Daftar aturan cek; jumlah `points` harus tepat 100 |

## 2. Skema satu cek

| Field | Jenis | Wajib | Keterangan |
|---|---|---|---|
| `type` | string | Ya | Jenis cek (lihat §3) |
| `range` | string | Bila range | Alamat range A1, mis. `"D2:D11"` (untuk `value_each`, `is_formula`, `formula_uses`, `urutan`, `filter_aktif`, `format_angka`, `bersih`) |
| `cell` | string | Bila sel | Alamat satu sel A1, mis. `"D12"` (untuk `value`, `formula_uses` satu sel) |
| `evaluator` | objek | Bila nilai | Evaluator nilai harapan (lihat §4; untuk `value` dan `value_each`) |
| `functions` | array string | Bila fungsi | Fungsi yang diizinkan (untuk `formula_uses`; huruf besar, mis. `["SUM", "SUBTOTAL"]`) |
| `points` | number | Ya | Poin bila cek lulus (bilangan bulat ≥ 0) |
| `label` | string | Ya | Teks tampil di daftar centang hasil |
| `nama` | string | Bila sheet | Nama sheet yang harus ada (untuk `sheet_ada`) |
| `arah` | string | Bila urutan | `"naik"` atau `"turun"` (untuk `urutan`) |
| `kolom` | string | Bila urutan | Huruf kolom kunci urutan, mis. `"C"` (untuk `urutan`; bila kosong, kolom pertama range) |
| `format` | string | Bila format | `"mata_uang"`, `"persen"`, atau `"tanggal"` (7.13, untuk `format_angka`) |

Satu cek memakai `range` ATAU `cell`, tidak keduanya. `evaluator` hanya untuk
cek yang membandingkan nilai (`value`, `value_each`).

## 3. Katalog jenis cek

Jenis yang dipakai pemeriksa browser Tahap 1 (perilaku di bawah ini persis
seperti `periksaWorkbook` di `index.html`):

| Jenis | Arti | Kode bila gagal |
|---|---|---|
| `value` | Nilai satu sel (`cell`) cocok dengan nilai harapan (toleransi 0,01). Rumus tanpa cache → `nocache`. Nilai terbaca tapi salah → `sum`. | `sum`, `nocache` |
| `value_each` | Tiap sel di `range` cocok dengan nilai harapan (angka dengan toleransi 0,01, atau teks persis sama, peka huruf). Nilai terbaca tapi salah → `rowval`, kecuali bila seluruh range di baris total (baris ≥ 12) maka `sum`. Rumus tanpa cache → `nocache`. | `rowval`, `sum`, `nocache` |
| `is_formula` | Semua sel di `range` berisi rumus. Angka ketikan tanpa rumus → `hard`. Sel kosong tidak menghasilkan kode. | `hard` |
| `formula_uses` | Semua sel di sasaran berisi rumus yang memakai salah satu fungsi di `functions`. Fungsi lain → `sum`. Angka ketikan → `hard`. | `sum`, `hard` |
| `no_errors` | Tidak ada sel error (tipe `e`) di sheet. Ada → `err`. | `err` |
| `urutan` (7.5) | Data di `range` terurut `arah` (`naik`/`turun`) menurut kolom kunci `kolom`, dengan tiap baris tetap utuh (multiset baris file sama dengan multiset baris referensi — mengurutkan satu kolom saja gagal). | `urutan` |
| `filter_aktif` (7.5) | Filter otomatis terpasang pada `range` (rentang `auto_filter` mencakup range). | `filter` |
| `format_angka` (7.6) | Format `format` (`mata_uang`/`persen`/`tanggal`) terpasang pada semua sel di `range` ("mata_uang" = format mengandung "Rp", "persen" = mengandung "%", "tanggal" (7.13) = format mengandung token tanggal "y" atau "d" sesudah membuang teks dalam kutip). | `format` |

Jenis baru (untuk tugas Fase 7; mesinnya dibuat di Fase 3/7):

| Jenis | Arti | Kode bila gagal |
|---|---|---|
| `sheet_ada` | Sheet bernama `nama` ada di workbook. | `altered` |
| `bersih` | Data rusak di `range` sudah dibersihkan (angka bertipe teks jadi angka, baris ganda hilang, spasi liar terpotong, sel error teratasi) — untuk modifier "Perbaiki file rusak". | `bersih` |

Ditunda (Tahap 5): `chart_ada` (grafik ada), `pivot_ada` (PivotTable ada).

**Kode `altered`** (di luar jenis cek): data sumber diubah — sel tak-kosong
baris 2–11 di luar range cek berubah, sheet tidak ada, atau tugas pada aturan
tidak dikenal. Skor 0 bila sheet tidak ada atau tugas tidak dikenal.

## 4. Katalog evaluator (nilai harapan)

Evaluator menghitung nilai harapan satu sel dari data seed (AOA generator
tugas itu). `evaluator` selalu objek `{ "jenis": ..., ...parameter }`.

| Jenis | Parameter | Menggantikan ekspresi JS | Arti |
|---|---|---|---|
| `tetap` | `nilai` (number/string) | `expected` berupa angka | Nilai tetap, mis. `{ "jenis": "tetap", "nilai": 75 }` |
| `agregat` | `fungsi` (`"sum"`/`"avg"`), `range` | `sum(RANGE)`, `avg(RANGE)` | Jumlah/rata-rata nilai harapan range itu |
| `kali` | `kolom` (array, mis. `["B", "C"]`) | `B*C` | Perkalian nilai harapan kolom-kolom itu pada baris yang sama |
| `rata_kolom` | `kolom` (array, mis. `["B", "C"]`) | `avg(B,C)` | Rata-rata nilai harapan kolom-kolom itu pada baris yang sama |
| `hitung_kriteria` | `kolom` (range kolom, mis. `"B:F"`), `kriteria` (array, mis. `["H", "I", "A"]`) | `countif(B:F, H\|I\|A)` | Hitung sel pada rentang kolom di baris yang sama yang sama dengan kriteria. Kriteria dipilih dari daftar berurutan menurut urutan kolom target dalam range cek: kolom target pertama memakai kriteria pertama, dan seterusnya |
| `jumlah_kolom` | `baris_awal` (2), `baris_akhir` (11) | `sum(kolom)` | Jumlah nilai harapan sel pada kolom yang sama di baris `baris_awal`–`baris_akhir`; tiap nilai harapan dihitung dari aturan `value_each` `hitung_kriteria` yang mencakup kolom itu |
| `ambang` | `kolom`, `operator` (`>=`, `>`, `<=`, `<`, `=`, `<>`), `ambang` (number), `maka`, `selain` | `if(D>=75,'Lulus','Remedial')` | Bandingkan nilai harapan kolom rujukan pada baris yang sama dengan angka; hasilnya `maka` bila benar, `selain` bila salah (teks atau angka) |
| `bagi` (7.6) | `pembilang` (evaluator), `penyebut` (evaluator) — atau bentuk lama `kolom` + `pembagi` tetap | — | Pembagian dua nilai harapan (untuk margin/markup, persen dari anggaran) |
| `tambah` | `suku` (array evaluator) | — (direncanakan) | Jumlah beberapa nilai harapan |
| `bulat` | `nilai` (evaluator), `tempat` (number) | — (direncanakan) | Pembulatan (ROUND) ke `tempat` desimal |
| `jumlah_bersyarat` | `range`, `kriteria` | — (direncanakan, SUMIF) | Jumlah sel di range yang memenuhi kriteria |
| `jumlah_kriteria` (7.6) | `range`, `kolom_kriteria`, `kriteria` (satu nilai langsung — teks/angka — atau daftar sejajar sel sasaran) | SUMIF | Jumlah nilai di `range` pada baris yang kolom kriterianya sama dengan kriteria (bentuk daftar dipakai value_each rekap T3) |
| `hitung_bersyarat` (7.5) | `range`, `operator` (`=`, `<`, `<=`, `>`, `>=`, `<>`), `kriteria` (angka/teks) | COUNTIF satu kriteria | Hitung sel di range yang memenuhi kriteria (7.7: bila selnya jawaban dari cek `value_each` lain — mis. Bonus % dari IF bertingkat — nilainya diambil dari cek itu, bukan dari data seed) |
| `kurang` (7.5) | `a` (evaluator), `b` (evaluator) | — | Selisih dua nilai harapan (evaluator boleh bersarang) |
| `if_bertingkat` (7.7) | `kolom`, `tingkat` (daftar `{batas, nilai}` urut dari batas terbesar), `lainnya` | IF bertingkat | Bandingkan nilai harapan kolom rujukan dengan daftar batas; batas pertama yang terpenuhi (`>= batas`) menentukan nilai; bila tidak ada yang terpenuhi, pakai `lainnya` |
| `lembur` (7.8) | `jam`, `tarif`, `jam_awal` (1), `kali_awal` (1.5), `kali_lanjut` (2) | `IF(jam<=jam_awal, jam*tarif*kali_awal, tarif*kali_awal*jam_awal+(jam-jam_awal)*tarif*kali_lanjut)` | Upah lembur: jam pertama (`<= jam_awal`) dikali `kali_awal`, jam berikutnya dikali `kali_lanjut`; jam dan tarif dibaca dari kolom seed pada baris yang sama |
| `jual` (7.9) | `pokok`, `markup`, `pembulatan` (-2) | `ROUND(pokok*(1+markup), pembulatan)` | Harga jual: harga pokok dikali (1 + markup), dibulatkan ke `pembulatan` (Decimal, setengah menjauh dari nol, seperti ROUND Excel); pokok dan markup dibaca dari kolom seed pada baris yang sama |
| `cari` (7.10) | `kolom_kunci`, `kolom_acuan`, `kolom_nilai`, `baris_awal` (2), `baris_akhir` (21) | `VLOOKUP(kunci, acuan, 2, FALSE)` | Cari harga: kunci dibaca dari kolom seed pada baris yang sama, dicari di kolom acuan (baris_awal..baris_akhir), nilainya dari kolom nilai pada baris yang kuncinya cocok; bila kunci tidak ditemukan, nilai harapan kosong |
| `hitung_baris_kriteria` (7.11) | `range` (mis. `"A2:B11"`), `kriteria` (daftar `{kolom, nilai}`) | `COUNTIFS(A2:A11,"Jakarta",B2:B11,"Elektronik")` | Hitung baris di range yang memenuhi SEMUA pasangan kriteria (teks dibandingkan persis) |
| `teks` (7.12) | `kolom` (teks seed, mis. `"A"`), `bentuk` (`"rapi"`/`"depan"`/`"belakang"`/`"sapaan"`), `awalan` (untuk sapaan, mis. `"Halo, "`) | `PROPER(TRIM(A2))` / `LEFT(B2,FIND(" ",B2)-1)` / `RIGHT(B2,LEN(B2)-FIND(" ",B2))` / `CONCAT("Halo, ",C2)` | Bersihkan teks seed seperti TRIM + PROPER Excel (buang spasi depan/belakang/ganda, kapital di awal tiap kata); "depan" = kata pertama nama rapi, "belakang" = sisanya, "sapaan" = awalan + nama depan; selalu dari teks seed, bukan dari sel jawaban lain |
| `tanggal` (7.13) | `bentuk` (`"gabung"`/`"edate"`/`"kerja"`), `kolom_tahun`/`kolom_bulan`/`kolom_tanggal` (gabung), `kolom_tanggal` + `kolom_bulan` (edate), `kolom_awal`/`kolom_akhir` (kerja) | `DATE(B2,C2,D2)` / `EDATE(F2,E2)` / `NETWORKDAYS(F2,G2)` | Tanggal diwakili nomor seri Excel (hari sejak 1899-12-30); "gabung" = DATE dari kolom tahun/bulan/tanggal seed; "edate" = EDATE (tambah bulan, hari dijepit ke akhir bulan bila meluap) dari tanggal rujukan + kolom tempo seed; "kerja" = NETWORKDAYS (Senin–Jumat, ujung inklusif) antara dua tanggal rujukan; tanggal rujukan dibaca lewat cek `value_each` lain, seperti kali/bagi |

Evaluator `kali` (7.7): bila salah satu kolomnya bukan data seed (mis.
Bonus % hasil IF bertingkat), nilainya diambil dari cek `value_each`
lain yang mencakup sel itu — sama seperti `_agregat`.

`_agregat` (7.8): nilai rujukan didahulukan — sel jawaban yang tercakup
cek `value_each` lain (mis. Upah Lembur dari evaluator `lembur`)
nilainya diambil dari cek itu, bukan dari nilai seed mentah (mis. B*C
untuk kolom D). Bila tidak ada cek yang mencakup sel itu, rujukan jatuh
kembali ke nilai seed, jadi hasilnya sama seperti dulu untuk semua jenis
lama.

Evaluator `direncanakan` belum dipakai tugas Tahap 1; dipakai saat jenis tugas
baru dibuat (Fase 7) dan mesinnya dibuat di Fase 3/7. Parameter evaluator boleh
berisi evaluator lain (bersarang) bila nilainya perlu dihitung dulu.

**Nilai harapan kolom rujukan:** bila evaluator membaca kolom lain (mis.
`ambang` membaca kolom `D`), nilainya diambil dari nilai harapan kolom itu —
dari data seed, atau dari aturan `value_each` lain yang menghitung kolom itu
(bukan dari aturan `ambang` lain).

## 5. Kode masalah dan urutan pemilihan balasan

Kode masalah yang mungkin muncul, selalu dalam urutan tetap ini dan tanpa
duplikat: `altered`, `nocache`, `err`, `rowval`, `urutan`, `filter`, `format`,
`sum`, `hard`, `telat`.

- `altered`, `nocache`, `err`, `rowval`, `sum`, `hard` — dari pemeriksa (lihat §3).
- `urutan`, `filter`, `format`, `bersih` — dari jenis cek baru (§3).
- `telat` — dari modifier Batas waktu (Tantangan selesai melewati batas).
- Bila tidak ada kode masalah, balasan dari skor: `ok90` (≥ 90), `ok70`
  (70–89), `fail` (< 70).
- Kode baru (`urutan`, `filter`, `format`, `telat`, `bersih`) perlu 3 variasi
  kalimat masing-masing di `content/feedback.json` (dibuat saat jenis ceknya
  dipakai, paling lambat Fase 7).

## 6. Penilaian

- Skor 0–100: jumlah `points` cek yang lulus. Jumlah `points` semua cek dalam
  satu file aturan harus tepat 100. Lulus bila skor ≥ `pass` (Tahap 1: 70).
  Bonus bila skor ≥ 90 (hadiah 150 XP/150 koin menggantikan 100/100).
- `label` tiap cek tampil di daftar centang hasil, apa pun hasilnya.
- Nilai harapan `null` (tidak bisa dihitung dari seed) membuat cek itu tidak
  bisa lulus; bukan kesalahan file aturan.

## 7. Contoh lengkap (`rekap_penjualan` — data asli, ekspresi diganti evaluator)

```json
{
  "tugas": "rekap_penjualan",
  "sheet": "Data",
  "pass": 70,
  "checks": [
    {
      "type": "value_each",
      "range": "D2:D11",
      "evaluator": { "jenis": "kali", "kolom": ["B", "C"] },
      "points": 30,
      "label": "Total per produk benar (D2:D11)"
    },
    {
      "type": "is_formula",
      "range": "D2:D11",
      "points": 15,
      "label": "Total diisi dengan rumus (D2:D11)"
    },
    {
      "type": "value",
      "cell": "D12",
      "evaluator": { "jenis": "agregat", "fungsi": "sum", "range": "D2:D11" },
      "points": 20,
      "label": "Total penjualan benar (D12)"
    },
    {
      "type": "formula_uses",
      "cell": "D12",
      "functions": ["SUM", "SUBTOTAL"],
      "points": 10,
      "label": "Total penjualan memakai rumus jumlah (D12)"
    },
    {
      "type": "value",
      "cell": "D13",
      "evaluator": { "jenis": "agregat", "fungsi": "avg", "range": "D2:D11" },
      "points": 15,
      "label": "Rata-rata benar (D13)"
    },
    {
      "type": "formula_uses",
      "cell": "D13",
      "functions": ["AVERAGE"],
      "points": 5,
      "label": "Rata-rata memakai rumus rata-rata (D13)"
    },
    {
      "type": "no_errors",
      "points": 5,
      "label": "Tidak ada error di file"
    }
  ]
}
```

Pemetaan ekspresi di contoh ini: `B*C` → `kali`, `sum(D2:D11)` → `agregat`
(`sum`), `avg(D2:D11)` → `agregat` (`avg`).

## 8. Aturan validasi (untuk file aturan, dipakai Langkah 2.2)

- File JSON valid; `tugas` cocok dengan nama file; `sheet` tidak kosong;
  `pass` bilangan 70 (Tahap 1) atau sesuai jenis tugas.
- Tiap cek: `type` dikenal (§3); `range` atau `cell` ada (tepat satu);
  `points` bilangan bulat ≥ 0; `label` tidak kosong.
- `value`/`value_each` wajib punya `evaluator` dengan `jenis` dikenal (§4)
  dan parameter lengkap; `formula_uses` wajib punya `functions` tidak kosong.
- Jumlah `points` semua cek tepat 100.
- Tidak ada ekspresi teks (`expected` berupa string) di file aturan mana pun.
