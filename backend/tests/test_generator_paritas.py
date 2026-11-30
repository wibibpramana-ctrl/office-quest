"""Tes paritas generator (3.2): untuk 200 seed, data Python identik
dengan keluaran JS (perbandingan sha256 dari JSON kanonis).

Fixture ``fixtures/paritas-generator.json`` berisi sha256 dari
``JSON.stringify(aoa)`` keluaran JS (``buatDataTugas1/2/3``) untuk
200 seed x 3 tugas; dibuat oleh harness
``~/workspace/oq-test/uji-paritas-3.2.js``.
"""

import hashlib
import json
from pathlib import Path

from app.generator import aoa_ke_json, buat_data_tugas

FIXTURE = Path(__file__).resolve().parent / "fixtures" / "paritas-generator.json"


def _muat_fixture():
    with open(FIXTURE, encoding="utf-8") as f:
        return json.load(f)


def test_paritas_200_seed():
    data = _muat_fixture()
    assert data["jumlah_seed"] == 200
    assert len(data["entri"]) == 600
    gagal = []
    for entri in data["entri"]:
        aoa = buat_data_tugas(entri["tugas"], entri["seed"])
        sha = hashlib.sha256(aoa_ke_json(aoa).encode("utf-8")).hexdigest()
        if sha != entri["sha256"]:
            gagal.append(f'{entri["tugas"]} [{entri["seed"]!r}]')
    assert not gagal, f"paritas gagal untuk {len(gagal)} entri: {gagal[:5]}"


def test_bentuk_dan_batas_tugas1():
    aoa = buat_data_tugas("rekap_penjualan", "fixture-tahap2")
    assert len(aoa) == 13
    assert all(len(baris) == 4 for baris in aoa)
    assert aoa[0] == ["Produk", "Qty", "Harga", "Total"]
    assert aoa[11] == ["Total Penjualan", None, None, None]
    assert aoa[12] == ["Rata-rata", None, None, None]
    for baris in aoa[1:11]:
        assert 5 <= baris[1] <= 50  # Qty
        assert 2000 <= baris[2] <= 21500 and baris[2] % 500 == 0  # Harga
        assert baris[3] is None  # Total kosong


def test_bentuk_dan_status_tugas2():
    aoa = buat_data_tugas("absensi", "fixture-tahap2")
    assert len(aoa) == 12
    assert all(len(baris) == 9 for baris in aoa)
    assert aoa[0][0] == "Nama" and aoa[0][6:] == ["Hadir", "Izin", "Alfa"]
    assert aoa[11][0] == "Total"
    for baris in aoa[1:11]:
        assert all(s in ("H", "I", "A") for s in baris[1:6])
        assert baris[6:] == [None, None, None]


def test_tugas3_tepat_satu_jumlah_150():
    for seed in ["fixture-tahap2", "", "seed-paritas-000", "seed-paritas-197"]:
        aoa = buat_data_tugas("penilaian_magang", seed)
        assert len(aoa) == 11
        assert all(len(baris) == 5 for baris in aoa)
        jumlah = [baris[1] + baris[2] for baris in aoa[1:]]
        assert jumlah.count(150) == 1, f"seed {seed!r}: {jumlah}"
        assert all(50 <= baris[1] <= 100 and 50 <= baris[2] <= 100 for baris in aoa[1:])


def test_tugas_tidak_dikenal_ditolak():
    try:
        buat_data_tugas("tugas_asing", "seed-paritas-000")
    except ValueError:
        return
    raise AssertionError("tugas asing seharusnya ditolak")


# --- 7.3: tier 2-3 ---

def test_tier_beda_data_tier1_tetap():
    """Tier 2/3 menghasilkan data berbeda; tier 1 sama seperti sebelumnya."""
    from app.generator import buat_data_tugas

    for tugas in ("rekap_penjualan", "absensi", "penilaian_magang"):
        t1 = buat_data_tugas(tugas, "fixture-tahap2", 1)
        t2 = buat_data_tugas(tugas, "fixture-tahap2", 2)
        t3 = buat_data_tugas(tugas, "fixture-tahap2", 3)
        assert t1 != t2 != t3
        assert len(t2) > len(t1) and len(t3) > len(t2)


def test_tier_tidak_dikenal_ditolak():
    from app.generator import buat_data_tugas

    import pytest

    with pytest.raises(ValueError):
        buat_data_tugas("rekap_penjualan", "fixture-tahap2", 4)


# --- 7.5: stok_gudang ---

def test_bentuk_stok_gudang():
    """Tiap tier: header + data + ringkasan; Stok 0-40 tanpa ulang."""
    for tier, n, ringkasan in (
        (1, 10, ["Habis (Stok 0)", "Menipis (Stok 1-9)", "Aman (Stok 10+)"]),
        (2, 15, ["ATK", "Elektronik", "Kebersihan"]),
        (3, 20, ["Habis (Stok 0)", "Menipis (Stok 1-9)", "Aman (Stok 10+)",
                 "ATK", "Elektronik", "Kebersihan"]),
    ):
        aoa = buat_data_tugas("stok_gudang", "fixture-tahap2", tier)
        assert len(aoa) == 1 + n + len(ringkasan)
        assert all(len(baris) == 3 for baris in aoa)
        assert aoa[0] == ["Nama Barang", "Kategori", "Stok"]
        assert [b[0] for b in aoa[1 + n:]] == ringkasan
        stok = [b[2] for b in aoa[1:1 + n]]
        assert len(set(stok)) == n  # tanpa ulang
        assert all(isinstance(v, int) and 0 <= v <= 40 for v in stok)
        assert all(b[1] in ("ATK", "Elektronik", "Kebersihan") for b in aoa[1:1 + n])
        assert len({b[0] for b in aoa[1:1 + n]}) == n  # nama unik


def test_stok_paritas_tier():
    """Seed sama -> 10 barang pertama dan Stoknya sama di semua tier."""
    t1 = buat_data_tugas("stok_gudang", "fixture-tahap2", 1)
    t2 = buat_data_tugas("stok_gudang", "fixture-tahap2", 2)
    t3 = buat_data_tugas("stok_gudang", "fixture-tahap2", 3)
    assert t1[1:11] == t2[1:11] == t3[1:11]
    assert t2[11:16] == t3[11:16]
    assert t1 != t2 != t3


# --- 7.6: anggaran_acara ---

def test_bentuk_anggaran_acara():
    """Tiap tier: header (7 kolom, anggaran di G1) + data + ringkasan;
    Biaya kelipatan Rp10.000, Rp50.000-Rp500.000."""
    for tier, n, kats, anggaran in (
        (1, 10, ["Konsumsi", "Dekorasi", "Sewa"], 5000000),
        (2, 15, ["Konsumsi", "Dekorasi", "Sewa", "Dokumentasi"], 8000000),
        (3, 20, ["Konsumsi", "Dekorasi", "Sewa", "Dokumentasi", "Transportasi"], 12000000),
    ):
        aoa = buat_data_tugas("anggaran_acara", "fixture-tahap2", tier)
        assert len(aoa) == 1 + n + 1 + 2 * len(kats)
        assert aoa[0] == ["Item", "Kategori", "Biaya", None, None, "Anggaran Acara", anggaran]
        assert aoa[1 + n][0] == "Total Biaya"
        assert [b[0] for b in aoa[2 + n:2 + n + len(kats)]] == kats
        assert [b[0] for b in aoa[2 + n + len(kats):]] == [f"% {k}" for k in kats]
        biaya = [b[2] for b in aoa[1:1 + n]]
        assert all(isinstance(v, int) and 50000 <= v <= 500000 and v % 10000 == 0 for v in biaya)
        assert all(b[1] in kats for b in aoa[1:1 + n])
        assert len({b[0] for b in aoa[1:1 + n]}) == n  # nama unik


def test_anggaran_paritas_tier():
    """Seed sama -> 10 item pertama dan Biayanya sama di semua tier."""
    t1 = buat_data_tugas("anggaran_acara", "fixture-tahap2", 1)
    t2 = buat_data_tugas("anggaran_acara", "fixture-tahap2", 2)
    t3 = buat_data_tugas("anggaran_acara", "fixture-tahap2", 3)
    assert t1[1:11] == t2[1:11] == t3[1:11]
    assert t2[11:16] == t3[11:16]
    assert t1 != t2 != t3


# --- 7.7: bonus_sales ---

def test_bentuk_bonus_sales():
    """Tiap tier: header (4 kolom) + data + 4 baris ringkasan;
    Penjualan kelipatan Rp100.000, Rp500.000-Rp30.000.000; empat
    baris pertama mewakili keempat tingkat bonus."""
    from app.generator import persen_bonus

    for tier, n in ((1, 10), (2, 15), (3, 20)):
        aoa = buat_data_tugas("bonus_sales", "fixture-tahap2", tier)
        assert len(aoa) == 1 + n + 4
        assert aoa[0] == ["Nama Sales", "Penjualan", "Bonus %", "Bonus (Rp)"]
        assert [b[0] for b in aoa[1 + n:]] == [
            "Total Penjualan",
            "Total Bonus",
            "Rata-rata Bonus %",
            "Sales Bonus 10% ke atas",
        ]
        penjualan = [b[1] for b in aoa[1:1 + n]]
        assert all(isinstance(v, int) and 500000 <= v <= 30000000 and v % 100000 == 0 for v in penjualan)
        assert len({b[0] for b in aoa[1:1 + n]}) == n  # nama unik
        assert {persen_bonus(p) for p in penjualan[:4]} == {0, 0.05, 0.10, 0.15}


def test_bonus_paritas_tier():
    """Seed sama -> 10 sales pertama dan Penjualannya sama di semua tier."""
    t1 = buat_data_tugas("bonus_sales", "fixture-tahap2", 1)
    t2 = buat_data_tugas("bonus_sales", "fixture-tahap2", 2)
    t3 = buat_data_tugas("bonus_sales", "fixture-tahap2", 3)
    assert t1[1:11] == t2[1:11] == t3[1:11]
    assert t2[11:16] == t3[11:16]
    assert t1 != t2 != t3


# --- 7.8: hitung_lembur ---

def test_bentuk_hitung_lembur():
    """Tiap tier: header (4 kolom) + data + 4 baris ringkasan;
    Jam Lembur bilangan bulat 0-8; Upah per Jam kelipatan Rp5.000,
    Rp10.000-Rp50.000; empat baris pertama dipaksa (0, 1, 2, 6 jam)."""
    from app.generator import upah_lembur

    for tier, n in ((1, 10), (2, 15), (3, 20)):
        aoa = buat_data_tugas("hitung_lembur", "fixture-tahap2", tier)
        assert len(aoa) == 1 + n + 4
        assert aoa[0] == ["Nama Karyawan", "Jam Lembur", "Upah per Jam", "Upah Lembur"]
        assert [b[0] for b in aoa[1 + n:]] == [
            "Total Jam Lembur",
            "Total Upah Lembur",
            "Rata-rata Upah Lembur",
            "Karyawan Lembur di Atas 4 Jam",
        ]
        jam = [b[1] for b in aoa[1:1 + n]]
        tarif = [b[2] for b in aoa[1:1 + n]]
        assert all(isinstance(v, int) and 0 <= v <= 8 for v in jam)
        assert all(isinstance(v, int) and 10000 <= v <= 50000 and v % 5000 == 0 for v in tarif)
        assert len({b[0] for b in aoa[1:1 + n]}) == n  # nama unik
        assert jam[:4] == [0, 1, 2, 6]
        assert upah_lembur(0, 20000) == 0
        assert upah_lembur(1, 20000) == 30000
        assert upah_lembur(2, 20000) == 70000
        assert upah_lembur(6, 20000) == 230000


def test_lembur_paritas_tier():
    """Seed sama -> 10 karyawan pertama dan Jam/Tarifnya sama di semua tier."""
    t1 = buat_data_tugas("hitung_lembur", "fixture-tahap2", 1)
    t2 = buat_data_tugas("hitung_lembur", "fixture-tahap2", 2)
    t3 = buat_data_tugas("hitung_lembur", "fixture-tahap2", 3)
    assert t1[1:11] == t2[1:11] == t3[1:11]
    assert t2[11:16] == t3[11:16]
    assert t1 != t2 != t3


# --- 7.9: harga_jual ---

def test_bentuk_harga_jual():
    """Tiap tier: header (4 kolom) + data + 4 baris ringkasan;
    Harga Pokok kelipatan Rp1.000, Rp20.000-Rp499.000; Markup % dari
    daftar 9 nilai; empat baris pertama dipaksa (10%, 20%, 30%, 12%).
    Helper harga_jual: ROUND ke ratusan, setengah menjauh dari nol."""
    from app.generator import MARKUP_HARGA_JUAL, harga_jual

    for tier, n in ((1, 10), (2, 15), (3, 20)):
        aoa = buat_data_tugas("harga_jual", "fixture-tahap2", tier)
        assert len(aoa) == 1 + n + 4
        assert aoa[0] == ["Nama Produk", "Harga Pokok", "Markup %", "Harga Jual"]
        assert [b[0] for b in aoa[1 + n:]] == [
            "Total Harga Pokok",
            "Total Harga Jual",
            "Rata-rata Markup %",
            "Produk Markup 30% ke atas",
        ]
        pokok = [b[1] for b in aoa[1:1 + n]]
        markup = [b[2] for b in aoa[1:1 + n]]
        assert all(isinstance(v, int) and 20000 <= v <= 499000 and v % 1000 == 0 for v in pokok)
        assert all(m in MARKUP_HARGA_JUAL for m in markup)
        assert len({b[0] for b in aoa[1:1 + n]}) == n  # nama unik
        assert markup[:4] == [0.10, 0.20, 0.30, 0.12]
        assert harga_jual(47000, 0.18) == 55500
        assert harga_jual(447000, 0.12) == 500600
        assert harga_jual(20000, 0.10) == 22000
        assert harga_jual(20000, 0.50) == 30000


def test_jual_paritas_tier():
    """Seed sama -> 10 produk pertama dan Pokok/Markupnya sama di semua tier."""
    t1 = buat_data_tugas("harga_jual", "fixture-tahap2", 1)
    t2 = buat_data_tugas("harga_jual", "fixture-tahap2", 2)
    t3 = buat_data_tugas("harga_jual", "fixture-tahap2", 3)
    assert t1[1:11] == t2[1:11] == t3[1:11]
    assert t2[11:16] == t3[11:16]
    assert t1 != t2 != t3


def test_jual_tanpa_kasus_batas_pembulatan():
    """Tidak ada kombinasi (pokok, markup) yang jatuh tepat di batas
    .5 pembulatan ratusan — jadi ROUND biner Excel dan Decimal sepakat."""
    from decimal import Decimal

    from app.generator import MARKUP_HARGA_JUAL

    for k in range(20, 500):
        pokok = Decimal(k * 1000)
        for m in MARKUP_HARGA_JUAL:
            x = pokok * (Decimal(1) + Decimal(str(m)))
            assert x % 100 != 50


# --- 7.10: cari_harga ---

def test_bentuk_cari_harga():
    """Tiap tier: header (7 kolom) + data + 4 baris ringkasan; AOA
    mencapai baris 21 supaya tabel acuan F2:G21 lengkap; kode 4 baris
    pertama dipaksa [BRG-05, BRG-01, BRG-11, BRG-20]; jumlah 1-20;
    harga acuan kelipatan Rp5.000, Rp15.000-Rp295.000, 10 dari 20 di
    atas Rp100.000. Helper cari_harga: harga dari kode, None bila
    kode tidak ada."""
    from app.generator import DAFTAR_HARGA_CARI, cari_harga

    assert len(DAFTAR_HARGA_CARI) == 20
    assert [k for k, _n, _h in DAFTAR_HARGA_CARI] == [f"BRG-{i:02d}" for i in range(1, 21)]
    assert all(isinstance(h, int) and 15000 <= h <= 295000 and h % 5000 == 0 for _k, _n, h in DAFTAR_HARGA_CARI)
    assert sum(1 for _k, _n, h in DAFTAR_HARGA_CARI if h > 100000) == 10
    for tier, n in ((1, 10), (2, 15), (3, 20)):
        aoa = buat_data_tugas("cari_harga", "fixture-tahap2", tier)
        assert len(aoa) == max(1 + n + 4, 21)
        assert aoa[0] == ["Kode Barang", "Nama Barang", "Jumlah", "Harga Satuan", "Total Harga", "Kode", "Harga"]
        assert [b[0] for b in aoa[1 + n:5 + n]] == [
            "Total Jumlah",
            "Total Harga",
            "Rata-rata Harga Satuan",
            "Barang Harga di Atas 100.000",
        ]
        assert [b[0] for b in aoa[1:5]] == ["BRG-05", "BRG-01", "BRG-11", "BRG-20"]
        assert all(isinstance(b[2], int) and 1 <= b[2] <= 20 for b in aoa[1:1 + n])
        # Tabel acuan F2:G21 lengkap dan sama dengan daftar tetap.
        acuan = [(b[5], b[6]) for b in aoa[1:21]]
        assert acuan == [(k, h) for k, _n, h in DAFTAR_HARGA_CARI]
        assert cari_harga("BRG-05") == 185000
        assert cari_harga("BRG-20") == 15000
        assert cari_harga("BRG-99") is None


def test_cari_paritas_tier():
    """Seed sama -> 10 baris pertama sama di semua tier."""
    t1 = buat_data_tugas("cari_harga", "fixture-tahap2", 1)
    t2 = buat_data_tugas("cari_harga", "fixture-tahap2", 2)
    t3 = buat_data_tugas("cari_harga", "fixture-tahap2", 3)
    assert t1[1:11] == t2[1:11] == t3[1:11]
    assert t2[11:16] == t3[11:16]
    assert t1 != t2 != t3


# --- 7.11: laporan_wilayah ---

def test_bentuk_laporan_wilayah():
    """Tiap tier: header (4 kolom) + data + 6 baris ringkasan; 4 baris
    pertama dipaksa [(Jakarta, Elektronik), (Surabaya, ATK),
    (Jakarta, Kebersihan), (Surabaya, Elektronik)]; penjualan baris
    pertama dipaksa Rp1.500.000; penjualan kelipatan Rp10.000
    Rp100.000-Rp2.000.000; wilayah 5, kategori 3, sales 8 nama."""
    from app.generator import KATEGORI_LAPORAN, NAMA_SALES_LAPORAN, WILAYAH_LAPORAN

    assert WILAYAH_LAPORAN == ["Jakarta", "Bandung", "Surabaya", "Medan", "Makassar"]
    assert KATEGORI_LAPORAN == ["ATK", "Elektronik", "Kebersihan"]
    assert len(NAMA_SALES_LAPORAN) == 8
    for tier, n in ((1, 10), (2, 15), (3, 20)):
        aoa = buat_data_tugas("laporan_wilayah", "fixture-tahap2", tier)
        assert len(aoa) == 1 + n + 6
        assert aoa[0] == ["Wilayah", "Kategori", "Penjualan", "Sales"]
        assert [b[0] for b in aoa[1 + n:7 + n]] == [
            "Total Penjualan Jakarta",
            "Total Penjualan Surabaya",
            "Transaksi Elektronik di Jakarta",
            "Total Penjualan",
            "Rata-rata Penjualan",
            "Transaksi di Atas 1.000.000",
        ]
        assert [(b[0], b[1]) for b in aoa[1:5]] == [
            ("Jakarta", "Elektronik"),
            ("Surabaya", "ATK"),
            ("Jakarta", "Kebersihan"),
            ("Surabaya", "Elektronik"),
        ]
        assert aoa[1][2] == 1500000
        assert all(b[0] in WILAYAH_LAPORAN for b in aoa[1:1 + n])
        assert all(b[1] in KATEGORI_LAPORAN for b in aoa[1:1 + n])
        assert all(isinstance(b[2], int) and 100000 <= b[2] <= 2000000 and b[2] % 10000 == 0 for b in aoa[1:1 + n])
        assert all(b[3] in NAMA_SALES_LAPORAN for b in aoa[1:1 + n])
        # Selalu ada transaksi di atas Rp1.000.000 dan transaksi
        # Elektronik di Jakarta (baris pertama memaksa keduanya).
        assert sum(1 for b in aoa[1:1 + n] if b[2] > 1000000) >= 1
        assert sum(1 for b in aoa[1:1 + n] if b[0] == "Jakarta" and b[1] == "Elektronik") >= 1


def test_laporan_paritas_tier():
    """Seed sama -> 10 baris pertama sama di semua tier."""
    t1 = buat_data_tugas("laporan_wilayah", "fixture-tahap2", 1)
    t2 = buat_data_tugas("laporan_wilayah", "fixture-tahap2", 2)
    t3 = buat_data_tugas("laporan_wilayah", "fixture-tahap2", 3)
    assert t1[1:11] == t2[1:11] == t3[1:11]
    assert t2[11:16] == t3[11:16]
    assert t1 != t2 != t3


# --- 7.12: rapikan_teks ---

def test_bentuk_rapikan_teks():
    """Tiap tier: header (5 kolom) + data, tanpa baris ringkasan; 4 baris
    pertama dipaksa berantakan dengan pola berbeda (spasi ganda, kapital
    semua, spasi depan-belakang, campur aduk); baris berikutnya diundi
    (nama depan/belakang dari 10 nama + huruf acak + spasi 0-2/1-3)."""
    from app.generator import NAMA_BELAKANG_RAPIKAN, NAMA_DEPAN_RAPIKAN, PAKSA_RAPIKAN

    assert len(NAMA_DEPAN_RAPIKAN) == 10
    assert len(NAMA_BELAKANG_RAPIKAN) == 10
    assert PAKSA_RAPIKAN == [
        "andi   prasetyo",
        "BUDI SANTOSO",
        "  citra lestari  ",
        " dEwI  aNgGrAiNi",
    ]
    for tier, n in ((1, 10), (2, 15), (3, 20)):
        aoa = buat_data_tugas("rapikan_teks", "fixture-tahap2", tier)
        assert len(aoa) == 1 + n
        assert aoa[0] == ["Nama Berantakan", "Nama Rapi", "Nama Depan", "Nama Belakang", "Sapaan"]
        assert [b[0] for b in aoa[1:5]] == PAKSA_RAPIKAN
        # Tiap baris data: dua kata sesudah TRIM, dan jawaban kosong.
        for b in aoa[1:]:
            assert len(b[0].split()) == 2
            assert b[1:] == [None, None, None, None]
            assert b[0].split()[0].capitalize() in NAMA_DEPAN_RAPIKAN
            assert b[0].split()[1].capitalize() in NAMA_BELAKANG_RAPIKAN


def test_rapikan_paritas_tier():
    """Seed sama -> 10 baris pertama sama di semua tier."""
    t1 = buat_data_tugas("rapikan_teks", "fixture-tahap2", 1)
    t2 = buat_data_tugas("rapikan_teks", "fixture-tahap2", 2)
    t3 = buat_data_tugas("rapikan_teks", "fixture-tahap2", 3)
    assert t1[1:11] == t2[1:11] == t3[1:11]
    assert t2[11:16] == t3[11:16]
    assert t1 != t2 != t3


# --- 7.13: jatuh_tempo ---

def test_bentuk_jatuh_tempo():
    """Tiap tier: header (8 kolom) + data + 1 baris ringkasan; 4 baris
    pertama dipaksa [(1, 15, 1), (2, 28, 1), (12, 10, 2), (6, 1, 3)];
    tahun selalu 2026, bulan 1-12, tanggal 1-28, tempo 1-3 bulan."""
    from app.generator import PAKSA_JATUH_TEMPO

    assert PAKSA_JATUH_TEMPO == [(1, 15, 1), (2, 28, 1), (12, 10, 2), (6, 1, 3)]
    for tier, n in ((1, 10), (2, 15), (3, 20)):
        aoa = buat_data_tugas("jatuh_tempo", "fixture-tahap2", tier)
        assert len(aoa) == 1 + n + 1
        assert aoa[0] == ["Tagihan", "Tahun", "Bulan", "Tanggal", "Tempo (Bulan)", "Tanggal Terbit", "Jatuh Tempo", "Hari Kerja"]
        assert [(b[2], b[3], b[4]) for b in aoa[1:5]] == PAKSA_JATUH_TEMPO
        assert aoa[-1][0] == "Total Hari Kerja"
        assert aoa[-1][1:] == [None] * 7
        for i, b in enumerate(aoa[1:1 + n]):
            assert b[0] == f"INV-{i + 1:03d}"
            assert b[1] == 2026
            assert 1 <= b[2] <= 12
            assert 1 <= b[3] <= 28
            assert 1 <= b[4] <= 3
            assert b[5:] == [None, None, None]


def test_jatuh_tempo_paritas_tier():
    """Seed sama -> 10 baris pertama sama di semua tier."""
    t1 = buat_data_tugas("jatuh_tempo", "fixture-tahap2", 1)
    t2 = buat_data_tugas("jatuh_tempo", "fixture-tahap2", 2)
    t3 = buat_data_tugas("jatuh_tempo", "fixture-tahap2", 3)
    assert t1[1:11] == t2[1:11] == t3[1:11]
    assert t2[11:16] == t3[11:16]
    assert t1 != t2 != t3
