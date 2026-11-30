"""Generator data tugas Office Quest (Python, mode paritas).

Port persis dari generator JavaScript di ``index.html``
(``hashSeedFNV1a``, ``mulberry32``, ``buatDataTugas1/2/3``).
Aturan port:
- Hash FNV-1a 32-bit atas unit kode UTF-16 seed (seperti ``charCodeAt``).
- ``Math.imul`` = perkalian 32-bit (bit rendah saja).
- Semua operasi bit (``^``, ``|``, ``>>>``) memakai semantik int32/uint32
  JavaScript; pembagian akhir memakai float ganda (IEEE 754), sama
  seperti di JavaScript.
- Urutan pemanggilan rng tetap, supaya seed yang sama selalu
  menghasilkan data yang sama.

Mode paritas (sampai Langkah 3.6): seed masih publik, belum memakai
garam rahasia.
"""

import json
import math

from app.registri import ambil_jenis

# ---------------------------------------------------------------------------
# RNG: FNV-1a + mulberry32
# ---------------------------------------------------------------------------

_MASK_32 = 0xFFFFFFFF


def _u32(x):
    """Nilai x sebagai uint32 (``>>> 0`` di JavaScript)."""
    return x & _MASK_32


def _i32(x):
    """Nilai x sebagai int32 bertanda (``| 0`` di JavaScript)."""
    x &= _MASK_32
    return x - 0x100000000 if x >= 0x80000000 else x


def _imul(a, b):
    """Perkalian 32-bit seperti ``Math.imul`` (bit rendah, bertanda)."""
    return _i32(_u32(a) * _u32(b))


def hash_seed_fnv1a(seed):
    """Hash FNV-1a 32-bit untuk string seed (``hashSeedFNV1a`` di JS)."""
    h = 0x811C9DC5
    s = "" if seed is None else str(seed)
    # Unit kode UTF-16, seperti String.charCodeAt di JavaScript.
    data = s.encode("utf-16-le")
    for i in range(0, len(data), 2):
        h ^= data[i] | (data[i + 1] << 8)
        h = _imul(h, 0x01000193)
    return _u32(h)


class Mulberry32:
    """PRNG mulberry32: menghasilkan angka float di [0, 1)."""

    def __init__(self, a):
        self.t = _u32(a)

    def __call__(self):
        self.t = _u32(self.t + 0x6D2B79F5)
        r = _i32(self.t)
        r = _imul(r ^ (_u32(r) >> 15), r | 1)
        r = _i32(r ^ _i32(r + _imul(r ^ (_u32(r) >> 7), r | 61)))
        return _u32(r ^ (_u32(r) >> 14)) / 4294967296


def buat_rng_dari_seed(seed):
    """RNG dari seed string (``buatRngDariSeed`` di JS)."""
    return Mulberry32(hash_seed_fnv1a(seed))


# ---------------------------------------------------------------------------
# Data tugas
# ---------------------------------------------------------------------------

DAFTAR_PRODUK_TUGAS1 = [
    "Kopi Bubuk",
    "Teh Celup",
    "Gula Pasir",
    "Beras Premium",
    "Minyak Goreng",
    "Tepung Terigu",
    "Susu UHT",
    "Mie Instan",
    "Sabun Mandi",
    "Sampo",
]

DAFTAR_NAMA_TUGAS2 = [
    "Andi",
    "Budi",
    "Citra",
    "Dewi",
    "Eko",
    "Fitri",
    "Gilang",
    "Hana",
    "Irfan",
    "Joko",
]

DAFTAR_NAMA_TUGAS3 = [
    "Arif",
    "Bunga",
    "Candra",
    "Dina",
    "Fajar",
    "Gita",
    "Hendra",
    "Intan",
    "Kartika",
    "Lukman",
]


DAFTAR_PRODUK_TAMBAHAN_T2 = [
    "Kecap Manis",
    "Saus Sambal",
    "Kopi Sachet",
    "Teh Botol",
    "Gula Merah",
]

DAFTAR_PRODUK_TAMBAHAN_T3 = [
    "Beras Ketan",
    "Minyak Zaitun",
    "Tepung Maizena",
    "Susu Cokelat",
    "Mie Telur",
    "Sabun Cuci",
    "Sampo Bayi",
    "Pasta Gigi",
    "Tisu Basah",
    "Deterjen",
]

KATEGORI_PRODUK = {
    "Kopi Bubuk": "Minuman",
    "Teh Celup": "Minuman",
    "Susu UHT": "Minuman",
    "Kopi Sachet": "Minuman",
    "Teh Botol": "Minuman",
    "Susu Cokelat": "Minuman",
    "Sabun Mandi": "Perawatan",
    "Sampo": "Perawatan",
    "Sabun Cuci": "Perawatan",
    "Sampo Bayi": "Perawatan",
    "Pasta Gigi": "Perawatan",
    "Tisu Basah": "Perawatan",
    "Deterjen": "Perawatan",
}

DISKON_T2 = [0, 5, 10, 15]


def buat_data_tugas1(seed, tier=1):
    """Data Tugas 1 (rekap_penjualan) sebagai array of arrays.

    Tier 1: baris 1 header Produk/Qty/Harga/Total; baris 2-11 produk
    (Qty 5-50, Harga kelipatan 500 dari 2.000-21.500, Total kosong);
    baris 12 "Total Penjualan"; baris 13 "Rata-rata".
    Tier 2: 15 produk + kolom Diskon % dan Total Setelah Diskon;
    baris 17 "Total Penjualan", baris 18 "Rata-rata".
    Tier 3: 25 produk + kolom Kategori; sebagian Harga bertipe teks
    (produk ke-5, 10, 15, 20, 25); baris 27-29 subtotal per kategori,
    baris 30 "Total Penjualan", baris 31 "Rata-rata".
    Seed sama -> Qty/Harga 10 produk pertama sama di semua tier.
    """
    rng = buat_rng_dari_seed(seed)
    if tier == 1:
        aoa = [["Produk", "Qty", "Harga", "Total"]]
        for produk in DAFTAR_PRODUK_TUGAS1:
            qty = 5 + math.floor(rng() * 46)  # 5-50 inklusif
            harga = 2000 + math.floor(rng() * 40) * 500  # 2.000-21.500, kelipatan 500
            aoa.append([produk, qty, harga, None])
        aoa.append(["Total Penjualan", None, None, None])
        aoa.append(["Rata-rata", None, None, None])
        return aoa
    if tier == 2:
        produk_semua = DAFTAR_PRODUK_TUGAS1 + DAFTAR_PRODUK_TAMBAHAN_T2
        nilai = []
        for _ in produk_semua:
            qty = 5 + math.floor(rng() * 46)
            harga = 2000 + math.floor(rng() * 40) * 500
            nilai.append([qty, harga])
        diskon = [DISKON_T2[math.floor(rng() * len(DISKON_T2))] for _ in produk_semua]
        aoa = [["Produk", "Qty", "Harga", "Total", "Diskon %", "Total Setelah Diskon"]]
        for i, produk in enumerate(produk_semua):
            aoa.append([produk, nilai[i][0], nilai[i][1], None, diskon[i], None])
        aoa.append(["Total Penjualan", None, None, None, None, None])
        aoa.append(["Rata-rata", None, None, None, None, None])
        return aoa
    if tier == 3:
        produk_semua = (
            DAFTAR_PRODUK_TUGAS1 + DAFTAR_PRODUK_TAMBAHAN_T2 + DAFTAR_PRODUK_TAMBAHAN_T3
        )
        aoa = [["Produk", "Qty", "Harga", "Total", "Kategori"]]
        for i, produk in enumerate(produk_semua):
            qty = 5 + math.floor(rng() * 46)
            harga = 2000 + math.floor(rng() * 40) * 500
            harga_sel = str(harga) if i % 5 == 4 else harga
            aoa.append([produk, qty, harga_sel, None, KATEGORI_PRODUK.get(produk, "Makanan")])
        aoa.append(["Subtotal Makanan", None, None, None, None])
        aoa.append(["Subtotal Minuman", None, None, None, None])
        aoa.append(["Subtotal Perawatan", None, None, None, None])
        aoa.append(["Total Penjualan", None, None, None, None])
        aoa.append(["Rata-rata", None, None, None, None])
        return aoa
    raise ValueError(f"Tier tidak dikenal: {tier}")


DAFTAR_NAMA_TAMBAHAN_T2 = [
    "Lina",
    "Made",
    "Nina",
    "Oka",
    "Putri",
]

DAFTAR_NAMA_TAMBAHAN_T3 = [
    "Rina",
    "Sari",
    "Tono",
    "Udin",
    "Wati",
]


def _status_absensi(rng, tier):
    """Satu status absensi: tier 1 H/I/A (70/20/10), tier 2-3 H/I/A/T
    (60/15/10/15)."""
    r = rng()
    if tier == 1:
        return "H" if r < 0.7 else ("I" if r < 0.9 else "A")
    if r < 0.6:
        return "H"
    if r < 0.75:
        return "I"
    if r < 0.85:
        return "A"
    return "T"


def buat_data_tugas2(seed, tier=1):
    """Data Tugas 2 (absensi) sebagai array of arrays.

    Tier 1: baris 1 header Nama/hari Senin-Jumat/Hadir/Izin/Alfa;
    baris 2-11 nama karyawan dengan status H/I/A per hari
    (rng < 0,7 -> H; < 0,9 -> I; sisanya A), kolom Hadir/Izin/Alfa
    kosong; baris 12 "Total" dengan semua sel lain kosong.
    Tier 2: 15 karyawan + status T (Terlambat), kolom Terlambat;
    baris 17 "Total".
    Tier 3: 20 karyawan, 10 hari kerja (2 minggu) + kolom Kehadiran %;
    baris 22 "Total".
    Seed sama -> 10 karyawan pertama dan 5 hari pertama sama di semua tier.
    """
    rng = buat_rng_dari_seed(seed)
    if tier == 1:
        aoa = [
            ["Nama", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Hadir", "Izin", "Alfa"],
        ]
        for nama in DAFTAR_NAMA_TUGAS2:
            baris = [nama]
            for _ in range(5):
                baris.append(_status_absensi(rng, 1))
            baris.extend([None, None, None])
            aoa.append(baris)
        aoa.append(["Total", None, None, None, None, None, None, None, None])
        return aoa
    if tier == 2:
        nama_semua = DAFTAR_NAMA_TUGAS2 + DAFTAR_NAMA_TAMBAHAN_T2
        aoa = [
            ["Nama", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Hadir", "Izin", "Alfa", "Terlambat"],
        ]
        for nama in nama_semua:
            baris = [nama]
            for _ in range(5):
                baris.append(_status_absensi(rng, 2))
            baris.extend([None, None, None, None])
            aoa.append(baris)
        aoa.append(["Total", None, None, None, None, None, None, None, None, None])
        return aoa
    if tier == 3:
        nama_semua = DAFTAR_NAMA_TUGAS2 + DAFTAR_NAMA_TAMBAHAN_T2 + DAFTAR_NAMA_TAMBAHAN_T3
        aoa = [
            ["Nama", "Senin 1", "Selasa 1", "Rabu 1", "Kamis 1", "Jumat 1",
             "Senin 2", "Selasa 2", "Rabu 2", "Kamis 2", "Jumat 2",
             "Hadir", "Izin", "Alfa", "Terlambat", "Kehadiran %"],
        ]
        for nama in nama_semua:
            baris = [nama]
            for _ in range(10):
                baris.append(_status_absensi(rng, 3))
            baris.extend([None, None, None, None, None])
            aoa.append(baris)
        aoa.append(["Total"] + [None] * 15)
        return aoa
    raise ValueError(f"Tier tidak dikenal: {tier}")


DAFTAR_NAMA_TUGAS3_T2 = [
    "Maya",
    "Nadia",
    "Oscar",
    "Prita",
    "Rudi",
]

DAFTAR_NAMA_TUGAS3_T3 = [
    "Sinta",
    "Tania",
    "Umar",
    "Vina",
    "Yoga",
]


def buat_data_tugas3(seed, tier=1):
    """Data Tugas 3 (penilaian_magang) sebagai array of arrays.

    Tier 1: baris 1 header Nama/Nilai Teori/Nilai Praktik/Rata-rata/
    Keterangan; baris 2-11 peserta dengan Nilai Teori dan Nilai
    Praktik bilangan bulat 50-100, kolom Rata-rata dan Keterangan
    kosong. Tepat satu peserta dibuat rata-ratanya 75 (B + C = 150):
    baris lain yang kebetulan berjumlah 150 digeser C-nya +-1 supaya
    jumlahnya bukan 150, lalu baris paksa diisi B acak 50-100 dan
    C = 150 - B.
    Tier 2: 15 peserta + kolom Nilai Akhir (Teori 40% + Praktik 60%);
    Keterangan dari Nilai Akhir; tepat satu peserta Nilai Akhirnya 75
    (2B + 3C = 375, baris paksa 60/85).
    Tier 3: 20 peserta + kolom Nilai Tugas; Nilai Akhir =
    Teori 30% + Praktik 50% + Tugas 20%; tepat satu peserta Nilai
    Akhirnya 75 (3B + 5C + 2D = 750, baris paksa 70/80/70).
    Seed sama -> nilai Teori/Praktik 10 peserta pertama sama di semua tier.
    """
    rng = buat_rng_dari_seed(seed)
    if tier == 1:
        nilai = []
        for _ in DAFTAR_NAMA_TUGAS3:
            teori = 50 + math.floor(rng() * 51)  # 50-100 inklusif
            praktik = 50 + math.floor(rng() * 51)  # 50-100 inklusif
            nilai.append([teori, praktik])
        indeks_paksa = math.floor(rng() * len(DAFTAR_NAMA_TUGAS3))
        for i in range(len(nilai)):
            if i == indeks_paksa:
                continue
            if nilai[i][0] + nilai[i][1] == 150:
                nilai[i][1] = nilai[i][1] + 1 if nilai[i][1] < 100 else nilai[i][1] - 1
        teori_paksa = 50 + math.floor(rng() * 51)  # 50-100 inklusif
        nilai[indeks_paksa] = [teori_paksa, 150 - teori_paksa]
        aoa = [["Nama", "Nilai Teori", "Nilai Praktik", "Rata-rata", "Keterangan"]]
        for i, nama in enumerate(DAFTAR_NAMA_TUGAS3):
            aoa.append([nama, nilai[i][0], nilai[i][1], None, None])
        return aoa
    if tier == 2:
        nama_semua = DAFTAR_NAMA_TUGAS3 + DAFTAR_NAMA_TUGAS3_T2
        nilai = []
        for _ in nama_semua:
            teori = 50 + math.floor(rng() * 51)
            praktik = 50 + math.floor(rng() * 51)
            nilai.append([teori, praktik])
        indeks_paksa = math.floor(rng() * len(nama_semua))
        for i in range(len(nilai)):
            if i == indeks_paksa:
                continue
            if 2 * nilai[i][0] + 3 * nilai[i][1] == 375:
                nilai[i][1] = nilai[i][1] + 1 if nilai[i][1] < 100 else nilai[i][1] - 1
        nilai[indeks_paksa] = [60, 85]
        aoa = [["Nama", "Nilai Teori", "Nilai Praktik", "Rata-rata", "Keterangan", "Nilai Akhir"]]
        for i, nama in enumerate(nama_semua):
            aoa.append([nama, nilai[i][0], nilai[i][1], None, None, None])
        return aoa
    if tier == 3:
        nama_semua = (
            DAFTAR_NAMA_TUGAS3 + DAFTAR_NAMA_TUGAS3_T2 + DAFTAR_NAMA_TUGAS3_T3
        )
        nilai = []
        for _ in nama_semua:
            teori = 50 + math.floor(rng() * 51)
            praktik = 50 + math.floor(rng() * 51)
            tugas = 50 + math.floor(rng() * 51)
            nilai.append([teori, praktik, tugas])
        indeks_paksa = math.floor(rng() * len(nama_semua))
        for i in range(len(nilai)):
            if i == indeks_paksa:
                continue
            if 3 * nilai[i][0] + 5 * nilai[i][1] + 2 * nilai[i][2] == 750:
                nilai[i][2] = nilai[i][2] + 1 if nilai[i][2] < 100 else nilai[i][2] - 1
        nilai[indeks_paksa] = [70, 80, 70]
        aoa = [["Nama", "Nilai Teori", "Nilai Praktik", "Nilai Tugas", "Rata-rata", "Nilai Akhir", "Keterangan"]]
        for i, nama in enumerate(nama_semua):
            aoa.append([nama, nilai[i][0], nilai[i][1], nilai[i][2], None, None, None])
        return aoa
    raise ValueError(f"Tier tidak dikenal: {tier}")


DAFTAR_BARANG_STOK = [
    ("Kertas A4", "ATK"),
    ("Kabel HDMI", "Elektronik"),
    ("Sapu", "Kebersihan"),
    ("Pulpen Biru", "ATK"),
    ("Mouse", "Elektronik"),
    ("Pel", "Kebersihan"),
    ("Pensil 2B", "ATK"),
    ("Keyboard", "Elektronik"),
    ("Sabun Cuci", "Kebersihan"),
    ("Stapler", "ATK"),
    ("Baterai AA", "Elektronik"),
    ("Deterjen", "Kebersihan"),
    ("Map Plastik", "ATK"),
    ("Lampu LED", "Elektronik"),
    ("Ember", "Kebersihan"),
    ("Gunting", "ATK"),
    ("Stopkontak", "Elektronik"),
    ("Kemoceng", "Kebersihan"),
    ("Penggaris", "ATK"),
    ("Tinta Printer", "Elektronik"),
]

RINGKASAN_STATUS_STOK = ["Habis (Stok 0)", "Menipis (Stok 1-9)", "Aman (Stok 10+)"]
RINGKASAN_KATEGORI_STOK = ["ATK", "Elektronik", "Kebersihan"]


def _stok_unik(rng, n):
    """n nilai Stok berbeda 0-40 (tanpa ulang, supaya urutan Stok tegas)."""
    stok = []
    while len(stok) < n:
        v = math.floor(rng() * 41)  # 0-40 inklusif
        if v not in stok:
            stok.append(v)
    return stok


def buat_data_stok_gudang(seed, tier=1):
    """Data Stok Gudang sebagai array of arrays.

    Tier 1: 10 barang; urutkan Stok menaik; ringkasan Habis/Menipis/Aman.
    Tier 2: 15 barang; urutkan Stok menurun; ringkasan per kategori.
    Tier 3: 20 barang; urutkan Nama A-Z; ringkasan status + kategori.
    Seed sama -> 10 barang pertama dan Stoknya sama di semua tier.
    """
    rng = buat_rng_dari_seed(seed)
    if tier == 1:
        n = 10
    elif tier == 2:
        n = 15
    elif tier == 3:
        n = 20
    else:
        raise ValueError(f"Tier tidak dikenal: {tier}")
    stok = _stok_unik(rng, n)
    aoa = [["Nama Barang", "Kategori", "Stok"]]
    for i in range(n):
        nama, kategori = DAFTAR_BARANG_STOK[i]
        aoa.append([nama, kategori, stok[i]])
    if tier == 1:
        ringkasan = RINGKASAN_STATUS_STOK
    elif tier == 2:
        ringkasan = RINGKASAN_KATEGORI_STOK
    else:
        ringkasan = RINGKASAN_STATUS_STOK + RINGKASAN_KATEGORI_STOK
    for label in ringkasan:
        aoa.append([label, None, None])
    return aoa


DAFTAR_ITEM_ANGGARAN = [
    ("Nasi Kotak", "Konsumsi"),
    ("Bunga Meja", "Dekorasi"),
    ("Sewa Aula", "Sewa"),
    ("Snack Box", "Konsumsi"),
    ("Balon Dekorasi", "Dekorasi"),
    ("Sewa Kursi", "Sewa"),
    ("Air Mineral", "Konsumsi"),
    ("Spanduk", "Dekorasi"),
    ("Sewa Sound System", "Sewa"),
    ("Kopi & Teh", "Konsumsi"),
    ("Fotografer", "Dokumentasi"),
    ("Cetak Undangan", "Dokumentasi"),
    ("Sewa Proyektor", "Sewa"),
    ("Video Dokumentasi", "Dokumentasi"),
    ("Album Foto", "Dokumentasi"),
    ("Bensin Antar Jemput", "Transportasi"),
    ("Sewa Bus", "Transportasi"),
    ("Biaya Parkir", "Transportasi"),
    ("Buah Potong", "Konsumsi"),
    ("Lampu Hias", "Dekorasi"),
]

KATEGORI_ANGGARAN = {
    1: ["Konsumsi", "Dekorasi", "Sewa"],
    2: ["Konsumsi", "Dekorasi", "Sewa", "Dokumentasi"],
    3: ["Konsumsi", "Dekorasi", "Sewa", "Dokumentasi", "Transportasi"],
}

ANGGARAN_TOTAL = {1: 5000000, 2: 8000000, 3: 12000000}


def buat_data_anggaran_acara(seed, tier=1):
    """Data Anggaran Acara sebagai array of arrays.

    Baris 1: header Item | Kategori | Biaya + sel anggaran (F1
    "Anggaran Acara", G1 total anggaran per tier). Baris 2..(1+n) item
    (Biaya kelipatan Rp10.000, Rp50.000-Rp500.000). Di bawah tabel:
    "Total Biaya", total tiap kategori, lalu "% <kategori>" (persen
    dari anggaran total). Seed sama -> 10 item pertama dan Biayanya
    sama di semua tier.
    """
    rng = buat_rng_dari_seed(seed)
    if tier == 1:
        n = 10
    elif tier == 2:
        n = 15
    elif tier == 3:
        n = 20
    else:
        raise ValueError(f"Tier tidak dikenal: {tier}")
    biaya = [(5 + math.floor(rng() * 46)) * 10000 for _ in range(n)]
    aoa = [["Item", "Kategori", "Biaya", None, None, "Anggaran Acara", ANGGARAN_TOTAL[tier]]]
    for i in range(n):
        nama, kategori = DAFTAR_ITEM_ANGGARAN[i]
        aoa.append([nama, kategori, biaya[i]])
    aoa.append(["Total Biaya", None, None])
    for kategori in KATEGORI_ANGGARAN[tier]:
        aoa.append([kategori, None, None])
    for kategori in KATEGORI_ANGGARAN[tier]:
        aoa.append([f"% {kategori}", None, None])
    return aoa


DAFTAR_NAMA_SALES = [
    "Andi",
    "Budi",
    "Citra",
    "Dewi",
    "Eko",
    "Fitri",
    "Gita",
    "Hadi",
    "Intan",
    "Joko",
    "Kirana",
    "Lestari",
    "Made",
    "Nadia",
    "Putri",
    "Rizky",
    "Sari",
    "Tono",
    "Wulan",
    "Yudi",
]

# Batas bonus bertingkat (IF bertingkat): penjualan >= batas -> persen.
# Di bawah Rp5.000.000 -> 0%; Rp5-10 juta -> 5%; Rp10-20 juta -> 10%;
# Rp20 juta ke atas -> 15%.
TINGKAT_BONUS = [(20000000, 0.15), (10000000, 0.10), (5000000, 0.05)]


def persen_bonus(penjualan):
    """Persen bonus dari penjualan (dipakai tes paritas & dokumentasi)."""
    for batas, persen in TINGKAT_BONUS:
        if penjualan >= batas:
            return persen
    return 0


def buat_data_bonus_sales(seed, tier=1):
    """Data Bonus Sales sebagai array of arrays.

    Baris 1: header Nama Sales | Penjualan | Bonus % | Bonus (Rp).
    Baris 2..(1+n) sales (Penjualan kelipatan Rp100.000, Rp500.000-
    Rp30.000.000). Empat baris pertama dipaksa mewakili keempat
    tingkat bonus (di bawah 5 jt, 5-10 jt, 10-20 jt, 20 jt ke atas)
    supaya tiap tier melatih semua cabang IF. Di bawah tabel:
    "Total Penjualan" (kolom B), "Total Bonus" (kolom D),
    "Rata-rata Bonus %" (kolom C), "Sales Bonus 10% ke atas"
    (kolom C, hitung). Seed sama -> 10 sales pertama dan
    Penjualannya sama di semua tier.
    """
    rng = buat_rng_dari_seed(seed)
    if tier == 1:
        n = 10
    elif tier == 2:
        n = 15
    elif tier == 3:
        n = 20
    else:
        raise ValueError(f"Tier tidak dikenal: {tier}")
    penjualan = [
        (5 + math.floor(rng() * 45)) * 100000,
        (50 + math.floor(rng() * 50)) * 100000,
        (100 + math.floor(rng() * 100)) * 100000,
        (200 + math.floor(rng() * 101)) * 100000,
    ]
    penjualan += [(5 + math.floor(rng() * 296)) * 100000 for _ in range(n - 4)]
    aoa = [["Nama Sales", "Penjualan", "Bonus %", "Bonus (Rp)"]]
    for i in range(n):
        aoa.append([DAFTAR_NAMA_SALES[i], penjualan[i], None, None])
    aoa.append(["Total Penjualan", None, None, None])
    aoa.append(["Total Bonus", None, None, None])
    aoa.append(["Rata-rata Bonus %", None, None, None])
    aoa.append(["Sales Bonus 10% ke atas", None, None, None])
    return aoa


DAFTAR_NAMA_KARYAWAN = [
    "Agus",
    "Bambang",
    "Candra",
    "Dedi",
    "Endang",
    "Fajar",
    "Galih",
    "Heru",
    "Irfan",
    "Johan",
    "Kartika",
    "Lina",
    "Maya",
    "Nugroho",
    "Ratna",
    "Slamet",
    "Tania",
    "Usman",
    "Vera",
    "Wahyu",
]

# Aturan upah lembur (7.8): jam pertama 1,5x upah per jam; jam berikutnya
# 2x upah per jam. Jam 0 -> upah 0.
JAM_AWAL_LEMBUR = 1
KALI_AWAL_LEMBUR = 1.5
KALI_LANJUT_LEMBUR = 2


def upah_lembur(jam, tarif):
    """Upah lembur dari jam lembur dan upah per jam (dipakai tes paritas)."""
    if jam <= JAM_AWAL_LEMBUR:
        return jam * tarif * KALI_AWAL_LEMBUR
    return (
        tarif * KALI_AWAL_LEMBUR * JAM_AWAL_LEMBUR
        + (jam - JAM_AWAL_LEMBUR) * tarif * KALI_LANJUT_LEMBUR
    )


def buat_data_hitung_lembur(seed, tier=1):
    """Data Hitung Lembur sebagai array of arrays.

    Baris 1: header Nama Karyawan | Jam Lembur | Upah per Jam |
    Upah Lembur. Baris 2..(1+n) karyawan (Jam Lembur bilangan bulat
    0-8 jam; Upah per Jam kelipatan Rp5.000, Rp10.000-Rp50.000).
    Empat baris pertama dipaksa mewakili semua cabang rumus: 0 jam
    (tanpa lembur), 1 jam (batas jam pertama), 2 jam (masuk tarif
    lanjut), 6 jam (di atas 4 jam, masuk hitungan ringkasan).
    Di bawah tabel: "Total Jam Lembur" (kolom B), "Total Upah Lembur"
    (kolom D), "Rata-rata Upah Lembur" (kolom D),
    "Karyawan Lembur di Atas 4 Jam" (kolom B, hitung). Seed sama ->
    10 karyawan pertama dan Jam/Tarifnya sama di semua tier.
    """
    rng = buat_rng_dari_seed(seed)
    if tier == 1:
        n = 10
    elif tier == 2:
        n = 15
    elif tier == 3:
        n = 20
    else:
        raise ValueError(f"Tier tidak dikenal: {tier}")
    jam = []
    tarif = []
    for i in range(n):
        # Jam dan Tarif diundi per baris dalam satu putaran, supaya 10
        # baris pertama sama di semua tier (bila diundi sebagai dua
        # daftar terpisah, daftar kedua bergeser menurut n).
        if i == 0:
            j = 0
        elif i == 1:
            j = 1
        elif i == 2:
            j = 2
        elif i == 3:
            j = 6
        else:
            j = math.floor(rng() * 9)
        jam.append(j)
        tarif.append((2 + math.floor(rng() * 9)) * 5000)
    aoa = [["Nama Karyawan", "Jam Lembur", "Upah per Jam", "Upah Lembur"]]
    for i in range(n):
        aoa.append([DAFTAR_NAMA_KARYAWAN[i], jam[i], tarif[i], None])
    aoa.append(["Total Jam Lembur", None, None, None])
    aoa.append(["Total Upah Lembur", None, None, None])
    aoa.append(["Rata-rata Upah Lembur", None, None, None])
    aoa.append(["Karyawan Lembur di Atas 4 Jam", None, None, None])
    return aoa


DAFTAR_PRODUK_HARGA_JUAL = [
    "Buku Catatan A5",
    "Pulpen Gel",
    "Stapler",
    "Kertas A4",
    "Tas Ransel",
    "Botol Minum",
    "Mug Keramik",
    "Kaos Polos",
    "Topi",
    "Payung Lipat",
    "Jam Dinding",
    "Lampu Meja",
    "Mouse",
    "Keyboard",
    "Flashdisk 32GB",
    "Powerbank",
    "Earphone",
    "Tas Selempang",
    "Dompet Kulit",
    "Gantungan Kunci",
]

# Markup yang dipakai (7.9). Dipilih supaya ROUND(..., -2) tidak pernah
# jatuh tepat di batas .5: Harga Pokok kelipatan Rp1.000 dan markup dari
# daftar ini membuat Harga Pokok*(1+markup) mod 100 tidak pernah 50
# (dibuktikan uji numerik atas semua kombinasi), jadi pembulatan biner
# Excel dan desimal eksak selalu sepakat. Empat baris pertama dipaksa
# [10%, 20%, 30%, 12%] — 30% melatih batas hitungan ringkasan, 12%
# membuat ROUND benar-benar mengubah nilai (produk bukan kelipatan 100).
MARKUP_HARGA_JUAL = [0.10, 0.12, 0.18, 0.20, 0.22, 0.28, 0.30, 0.40, 0.50]
MARKUP_PAKSA_HARGA_JUAL = [0.10, 0.20, 0.30, 0.12]
PEMBULATAN_HARGA_JUAL = -2


def harga_jual(pokok, markup):
    """Harga jual dari harga pokok dan markup (dipakai tes paritas).

    ROUND(pokok*(1+markup), -2) gaya Excel (setengah menjauh dari nol).
    Dipakai Decimal supaya hasilnya eksak.
    """
    from decimal import Decimal, ROUND_HALF_UP

    # Kuantum = 10^(-digit): digit -2 -> 1E+2 (ratusan terdekat).
    hasil = (Decimal(str(pokok)) * (Decimal(1) + Decimal(str(markup)))).quantize(
        Decimal(1).scaleb(-PEMBULATAN_HARGA_JUAL), rounding=ROUND_HALF_UP
    )
    return float(hasil)


def buat_data_harga_jual(seed, tier=1):
    """Data Harga Jual sebagai array of arrays.

    Baris 1: header Nama Produk | Harga Pokok | Markup % | Harga Jual.
    Baris 2..(1+n) produk (Harga Pokok kelipatan Rp1.000,
    Rp20.000-Rp499.000; Markup % dari MARKUP_HARGA_JUAL). Empat baris
    pertama dipaksa mewakili markup 10%, 20%, 30%, 12%. Di bawah tabel:
    "Total Harga Pokok" (kolom B), "Total Harga Jual" (kolom D),
    "Rata-rata Markup %" (kolom C), "Produk Markup 30% ke atas"
    (kolom C, hitung). Seed sama -> 10 produk pertama dan
    Pokok/Markupnya sama di semua tier.
    """
    rng = buat_rng_dari_seed(seed)
    if tier == 1:
        n = 10
    elif tier == 2:
        n = 15
    elif tier == 3:
        n = 20
    else:
        raise ValueError(f"Tier tidak dikenal: {tier}")
    pokok = []
    markup = []
    for i in range(n):
        # Pokok dan Markup diundi per baris dalam satu putaran, supaya 10
        # baris pertama sama di semua tier (bila diundi sebagai dua
        # daftar terpisah, daftar kedua bergeser menurut n — pelajaran 7.8).
        if i < len(MARKUP_PAKSA_HARGA_JUAL):
            m = MARKUP_PAKSA_HARGA_JUAL[i]
        else:
            m = MARKUP_HARGA_JUAL[math.floor(rng() * len(MARKUP_HARGA_JUAL))]
        markup.append(m)
        pokok.append((20 + math.floor(rng() * 480)) * 1000)
    aoa = [["Nama Produk", "Harga Pokok", "Markup %", "Harga Jual"]]
    for i in range(n):
        aoa.append([DAFTAR_PRODUK_HARGA_JUAL[i], pokok[i], markup[i], None])
    aoa.append(["Total Harga Pokok", None, None, None])
    aoa.append(["Total Harga Jual", None, None, None])
    aoa.append(["Rata-rata Markup %", None, None, None])
    aoa.append(["Produk Markup 30% ke atas", None, None, None])
    return aoa


# Tabel harga acuan Cari Harga (7.10): 20 barang, kode BRG-01..BRG-20.
# Nama dipakai ulang dari DAFTAR_PRODUK_HARGA_JUAL; harga TETAP per
# barang (kelipatan Rp5.000, Rp15.000-Rp295.000) supaya tabel acuan sama
# di semua tier dan seed. 10 dari 20 harga di atas Rp100.000 — batas
# hitungan ringkasan.
DAFTAR_HARGA_CARI = [
    ("BRG-01", "Buku Catatan A5", 45000),
    ("BRG-02", "Pulpen Gel", 25000),
    ("BRG-03", "Stapler", 75000),
    ("BRG-04", "Kertas A4", 35000),
    ("BRG-05", "Tas Ransel", 185000),
    ("BRG-06", "Botol Minum", 65000),
    ("BRG-07", "Mug Keramik", 55000),
    ("BRG-08", "Kaos Polos", 95000),
    ("BRG-09", "Topi", 45000),
    ("BRG-10", "Payung Lipat", 125000),
    ("BRG-11", "Jam Dinding", 225000),
    ("BRG-12", "Lampu Meja", 145000),
    ("BRG-13", "Mouse", 175000),
    ("BRG-14", "Keyboard", 235000),
    ("BRG-15", "Flashdisk 32GB", 85000),
    ("BRG-16", "Powerbank", 295000),
    ("BRG-17", "Earphone", 135000),
    ("BRG-18", "Tas Selempang", 165000),
    ("BRG-19", "Dompet Kulit", 275000),
    ("BRG-20", "Gantungan Kunci", 15000),
]
KODE_PAKSA_CARI_HARGA = ["BRG-05", "BRG-01", "BRG-11", "BRG-20"]


def cari_harga(kode):
    """Harga satuan dari kode barang (dipakai tes paritas)."""
    for k, _nama, harga in DAFTAR_HARGA_CARI:
        if k == kode:
            return harga
    return None


def buat_data_cari_harga(seed, tier=1):
    """Data Cari Harga sebagai array of arrays.

    Baris 1: header Kode Barang | Nama Barang | Jumlah | Harga Satuan |
    Total Harga | Kode | Harga. Kolom F-G baris 2-21 adalah tabel harga
    acuan (20 barang, tetap di semua tier). Baris 2..(1+n) permintaan:
    kode diundi (boleh berulang — barang yang sama bisa diminta dua
    kali), jumlah 1-20. Empat baris pertama dipaksa [BRG-05, BRG-01,
    BRG-11, BRG-20] supaya tiap tier melatih harga di atas dan di bawah
    Rp100.000. Di bawah tabel: "Total Jumlah" (kolom C), "Total Harga"
    (kolom E), "Rata-rata Harga Satuan" (kolom D), "Barang Harga di Atas
    100.000" (kolom D, hitung). Bila n < 20, baris tambahan sesudah
    ringkasan hanya membawa tabel acuan (kolom F-G). Seed sama -> 10
    baris pertama sama di semua tier.
    """
    rng = buat_rng_dari_seed(seed)
    if tier == 1:
        n = 10
    elif tier == 2:
        n = 15
    elif tier == 3:
        n = 20
    else:
        raise ValueError(f"Tier tidak dikenal: {tier}")
    kode = []
    jumlah = []
    for i in range(n):
        # Kode dan Jumlah diundi per baris dalam satu putaran, supaya 10
        # baris pertama sama di semua tier (pelajaran 7.8).
        if i < len(KODE_PAKSA_CARI_HARGA):
            k = KODE_PAKSA_CARI_HARGA[i]
        else:
            k = DAFTAR_HARGA_CARI[math.floor(rng() * len(DAFTAR_HARGA_CARI))][0]
        kode.append(k)
        jumlah.append(1 + math.floor(rng() * 20))
    nama = {k: nm for k, nm, _h in DAFTAR_HARGA_CARI}
    aoa = [["Kode Barang", "Nama Barang", "Jumlah", "Harga Satuan", "Total Harga", "Kode", "Harga"]]
    for i in range(n):
        aoa.append([kode[i], nama[kode[i]], jumlah[i], None, None, None, None])
    aoa.append(["Total Jumlah", None, None, None, None, None, None])
    aoa.append(["Total Harga", None, None, None, None, None, None])
    aoa.append(["Rata-rata Harga Satuan", None, None, None, None, None, None])
    aoa.append(["Barang Harga di Atas 100.000", None, None, None, None, None, None])
    # Baris tambahan hanya untuk tabel acuan (kolom F-G): AOA harus
    # mencapai baris 21 supaya F2:G21 lengkap (T1: 6 baris, T2: 1 baris).
    while len(aoa) < 21:
        aoa.append([None, None, None, None, None, None, None])
    # Isi tabel acuan F2:G21 (20 barang).
    for r in range(20):
        k, _nm, harga = DAFTAR_HARGA_CARI[r]
        aoa[1 + r][5] = k
        aoa[1 + r][6] = harga
    return aoa


# Laporan Wilayah (7.11): 5 wilayah, 3 kategori, 8 nama sales.
# Penjualan kelipatan Rp10.000, Rp100.000-Rp2.000.000. Empat baris
# pertama dipaksa [(Jakarta, Elektronik), (Surabaya, ATK),
# (Jakarta, Kebersihan), (Surabaya, Elektronik)] supaya tiap tier
# melatih SUMIFS Jakarta dan Surabaya serta COUNTIFS Elektronik di
# Jakarta; baris pertama penjualannya dipaksa Rp1.500.000 supaya
# selalu ada transaksi di atas Rp1.000.000.
WILAYAH_LAPORAN = ["Jakarta", "Bandung", "Surabaya", "Medan", "Makassar"]
KATEGORI_LAPORAN = ["ATK", "Elektronik", "Kebersihan"]
NAMA_SALES_LAPORAN = ["Andi", "Budi", "Citra", "Dewi", "Eko", "Fitri", "Gita", "Hadi"]
PAKSA_LAPORAN = [
    ("Jakarta", "Elektronik"),
    ("Surabaya", "ATK"),
    ("Jakarta", "Kebersihan"),
    ("Surabaya", "Elektronik"),
]


def buat_data_laporan_wilayah(seed, tier=1):
    """Data Laporan Wilayah sebagai array of arrays.

    Baris 1: header Wilayah | Kategori | Penjualan | Sales.
    Baris 2..(1+n) transaksi: wilayah, kategori, penjualan, dan sales
    diundi per baris dalam satu putaran, supaya 10 baris pertama sama
    di semua tier (pelajaran 7.8). Di bawah tabel: "Total Penjualan
    Jakarta" (SUMIFS), "Total Penjualan Surabaya" (SUMIFS), "Transaksi
    Elektronik di Jakarta" (COUNTIFS dua kriteria), "Total Penjualan"
    (SUM), "Rata-rata Penjualan" (AVERAGE), "Transaksi di Atas
    1.000.000" (COUNTIF >1000000). Nilai ringkasan di kolom C.
    Kolom Sales hanya label — tidak dipakai aturan mana pun, jadi
    varian data-diubah mengubah nama sales pertama.
    """
    rng = buat_rng_dari_seed(seed)
    if tier == 1:
        n = 10
    elif tier == 2:
        n = 15
    elif tier == 3:
        n = 20
    else:
        raise ValueError(f"Tier tidak dikenal: {tier}")
    aoa = [["Wilayah", "Kategori", "Penjualan", "Sales"]]
    for i in range(n):
        if i < len(PAKSA_LAPORAN):
            wilayah, kategori = PAKSA_LAPORAN[i]
        else:
            wilayah = WILAYAH_LAPORAN[math.floor(rng() * len(WILAYAH_LAPORAN))]
            kategori = KATEGORI_LAPORAN[math.floor(rng() * len(KATEGORI_LAPORAN))]
        if i == 0:
            penjualan = 1500000
        else:
            penjualan = (10 + math.floor(rng() * 191)) * 10000
        sales = NAMA_SALES_LAPORAN[math.floor(rng() * len(NAMA_SALES_LAPORAN))]
        aoa.append([wilayah, kategori, penjualan, sales])
    aoa.append(["Total Penjualan Jakarta", None, None, None])
    aoa.append(["Total Penjualan Surabaya", None, None, None])
    aoa.append(["Transaksi Elektronik di Jakarta", None, None, None])
    aoa.append(["Total Penjualan", None, None, None])
    aoa.append(["Rata-rata Penjualan", None, None, None])
    aoa.append(["Transaksi di Atas 1.000.000", None, None, None])
    return aoa


# Rapikan Teks (7.12): 10 nama depan, 10 nama belakang. Empat baris
# pertama dipaksa berantakan dengan pola berbeda (spasi ganda,
# kapital semua, spasi depan-belakang, campur aduk) supaya tiap tier
# melatih keempat pola; baris berikutnya diundi (nama + gaya acak
# huruf + spasi depan/belakang/tengah 0-2).
NAMA_DEPAN_RAPIKAN = ["Andi", "Budi", "Citra", "Dewi", "Eko", "Fitri", "Gita", "Hadi", "Intan", "Joko"]
NAMA_BELAKANG_RAPIKAN = ["Prasetyo", "Santoso", "Lestari", "Anggraini", "Wijaya", "Kusuma", "Rahmawati", "Nugroho", "Saputra", "Hartono"]
PAKSA_RAPIKAN = [
    "andi   prasetyo",
    "BUDI SANTOSO",
    "  citra lestari  ",
    " dEwI  aNgGrAiNi",
]


def _acak_huruf(teks, rng):
    """Acak besar-kecil tiap huruf (7.12)."""
    hasil = []
    for h in teks:
        if h.isalpha() and rng() < 0.5:
            hasil.append(h.upper())
        else:
            hasil.append(h.lower())
    return "".join(hasil)


def buat_data_rapikan_teks(seed, tier=1):
    """Data Rapikan Teks sebagai array of arrays.

    Baris 1: header Nama Berantakan | Nama Rapi | Nama Depan |
    Nama Belakang | Sapaan. Baris 2..(1+n) nama berantakan: nama depan
    + belakang diundi per baris dalam satu putaran, supaya 10 baris
    pertama sama di semua tier (pelajaran 7.8). Jawaban (kolom B-E)
    dihitung pemain: B = PROPER(TRIM(A)), C = LEFT(B, FIND(" ", B)-1),
    D = RIGHT(B, LEN(B)-FIND(" ", B)), E = CONCAT("Halo, ", C).
    Tidak ada baris ringkasan — semua jawaban per baris.
    """
    rng = buat_rng_dari_seed(seed)
    if tier == 1:
        n = 10
    elif tier == 2:
        n = 15
    elif tier == 3:
        n = 20
    else:
        raise ValueError(f"Tier tidak dikenal: {tier}")
    aoa = [["Nama Berantakan", "Nama Rapi", "Nama Depan", "Nama Belakang", "Sapaan"]]
    for i in range(n):
        if i < len(PAKSA_RAPIKAN):
            berantakan = PAKSA_RAPIKAN[i]
        else:
            depan = NAMA_DEPAN_RAPIKAN[math.floor(rng() * len(NAMA_DEPAN_RAPIKAN))]
            belakang = NAMA_BELAKANG_RAPIKAN[math.floor(rng() * len(NAMA_BELAKANG_RAPIKAN))]
            nama = _acak_huruf(depan + " " + belakang, rng)
            depan_spasi = " " * math.floor(rng() * 3)
            belakang_spasi = " " * math.floor(rng() * 3)
            tengah = " " * (1 + math.floor(rng() * 3))
            bagian = nama.split(" ", 1)
            berantakan = depan_spasi + bagian[0] + tengah + bagian[1] + belakang_spasi
        aoa.append([berantakan, None, None, None, None])
    return aoa


# Jatuh Tempo (7.13): 4 baris pertama dipaksa (Jan 2026 tempo 1,
# Feb 2026 tempo 1, Des 2026 tempo 2 — melewati tahun —, Jun 2026
# tempo 3); baris berikutnya diundi (bulan 1-12, tanggal 1-28, tempo
# 1-3 bulan). Tanggal dibatasi 1-28 supaya EDATE tidak pernah
# menjepit hari (semua bulan punya tanggal 1-28). "Tanggal acuan"
# TETAP: semua tanggal terbit dan tempo tertulis di data — tidak ada
# TODAY() — supaya harapan selalu sama dari seed mana pun.
PAKSA_JATUH_TEMPO = [
    (1, 15, 1),
    (2, 28, 1),
    (12, 10, 2),
    (6, 1, 3),
]


def buat_data_jatuh_tempo(seed, tier=1):
    """Data Jatuh Tempo sebagai array of arrays.

    Baris 1: header Tagihan | Tahun | Bulan | Tanggal | Tempo (Bulan) |
    Tanggal Terbit | Jatuh Tempo | Hari Kerja. Baris 2..(1+n) data
    seed (tagihan INV-001..., tahun 2026, bulan, tanggal, tempo);
    jawaban di F-H dihitung pemain: F = DATE(Tahun, Bulan, Tanggal),
    G = EDATE(F, Tempo), H = NETWORKDAYS(F, G). Baris ringkasan di
    akhir (label "Total Hari Kerja" di kolom A, nilai di kolom H):
    H = SUM(Hari Kerja). Diundi per baris dalam satu putaran, supaya
    10 baris pertama sama di semua tier (pelajaran 7.8).
    """
    rng = buat_rng_dari_seed(seed)
    if tier == 1:
        n = 10
    elif tier == 2:
        n = 15
    elif tier == 3:
        n = 20
    else:
        raise ValueError(f"Tier tidak dikenal: {tier}")
    aoa = [["Tagihan", "Tahun", "Bulan", "Tanggal", "Tempo (Bulan)", "Tanggal Terbit", "Jatuh Tempo", "Hari Kerja"]]
    for i in range(n):
        if i < len(PAKSA_JATUH_TEMPO):
            bulan, tanggal, tempo = PAKSA_JATUH_TEMPO[i]
        else:
            bulan = 1 + math.floor(rng() * 12)
            tanggal = 1 + math.floor(rng() * 28)
            tempo = 1 + math.floor(rng() * 3)
        aoa.append([f"INV-{i + 1:03d}", 2026, bulan, tanggal, tempo, None, None, None])
    aoa.append(["Total Hari Kerja", None, None, None, None, None, None, None])
    return aoa


def buat_data_tugas(tugas_id, seed, tier=1):
    """Data tugas sebagai array of arrays untuk sheet "Data".

    ``tugas_id`` diambil dari registri; fungsi generatornya dipanggil
    dari modul ini berdasarkan nama di entri registri.
    """
    entri = ambil_jenis(tugas_id)
    try:
        fungsi = globals()[entri["generator"]]
    except KeyError:
        raise ValueError(f"Generator tidak dikenal: {entri['generator']}") from None
    return fungsi(seed, tier)


def aoa_ke_json(aoa):
    """Serialisasi kanonis AOA, sama dengan ``JSON.stringify`` di JS
    untuk data ini (tanpa spasi, tanpa escape Unicode)."""
    return json.dumps(aoa, ensure_ascii=False, separators=(",", ":"))
