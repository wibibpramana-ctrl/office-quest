"""Tes registri jenis tugas (7.1): tiga jenis lama pindah ke registri,
keempat titik dispatch membacanya, dan id tak dikenal ditolak.
"""

import pytest

import app.generator as generator
from app.checker import muat_aturan
from app.registri import ambil_jenis, daftar_jenis, jenis_dikenal
from app.template import nama_file_template
from app.tiket import GalatTiket, terbitkan_tiket


def test_tiga_jenis_lama_dalam_urutan():
    assert daftar_jenis() == [
        "rekap_penjualan",
        "absensi",
        "penilaian_magang",
        "stok_gudang",
        "anggaran_acara",
        "bonus_sales",
        "hitung_lembur",
        "harga_jual",
        "cari_harga",
        "laporan_wilayah",
        "rapikan_teks",
        "jatuh_tempo",
    ]


def test_entri_lengkap_dan_konsisten():
    for tugas_id in daftar_jenis():
        entri = ambil_jenis(tugas_id)
        assert entri["jabatan_minimal"] in ("Magang", "Staff")
        assert entri["skill"] and entri["brief"]
        # Generator yang dirujuk registri ada dan menghasilkan data.
        fungsi = getattr(generator, entri["generator"])
        assert fungsi("benih-uji")
        # File aturan yang dirujuk registri termuat dan cocok id-nya.
        assert muat_aturan(tugas_id)["tugas"] == tugas_id


def test_nama_file_template_sama_dengan_yang_lama():
    assert nama_file_template("rekap_penjualan") == "Template Rekap Penjualan Mingguan.xlsx"
    assert nama_file_template("absensi") == "Template Absensi Karyawan.xlsx"
    assert nama_file_template("penilaian_magang") == "Template Penilaian Magang.xlsx"
    assert nama_file_template("anggaran_acara") == "Template Anggaran Acara.xlsx"
    assert nama_file_template("bonus_sales") == "Template Bonus Sales.xlsx"
    assert nama_file_template("hitung_lembur") == "Template Hitung Lembur.xlsx"
    assert nama_file_template("harga_jual") == "Template Harga Jual.xlsx"
    assert nama_file_template("cari_harga") == "Template Cari Harga.xlsx"
    assert nama_file_template("laporan_wilayah") == "Template Laporan Wilayah.xlsx"
    assert nama_file_template("rapikan_teks") == "Template Rapikan Teks.xlsx"
    assert nama_file_template("jatuh_tempo") == "Template Jatuh Tempo.xlsx"


def test_skill_dan_brief_sama_dengan_yang_lama():
    assert ambil_jenis("rekap_penjualan")["skill"] == ["perkalian", "SUM", "AVERAGE"]
    assert ambil_jenis("absensi")["skill"] == ["COUNTIF", "SUM"]
    assert ambil_jenis("penilaian_magang")["skill"] == ["AVERAGE", "IF"]
    assert ambil_jenis("rekap_penjualan")["brief"][0].startswith("Pagi! Tolong rekap")
    assert ambil_jenis("absensi")["brief"][0].startswith("Bu Wati dari HRD")
    assert ambil_jenis("penilaian_magang")["brief"][0].startswith("Tolong nilai anak magang")
    assert ambil_jenis("cari_harga")["jabatan_minimal"] == "Staff"
    assert ambil_jenis("cari_harga")["skill"] == ["VLOOKUP", "XLOOKUP"]
    assert ambil_jenis("laporan_wilayah")["jabatan_minimal"] == "Staff"
    assert ambil_jenis("laporan_wilayah")["skill"] == ["SUMIFS", "COUNTIFS"]
    assert ambil_jenis("rapikan_teks")["jabatan_minimal"] == "Staff"
    assert ambil_jenis("rapikan_teks")["skill"] == ["TRIM", "PROPER", "LEFT", "RIGHT"]
    assert ambil_jenis("jatuh_tempo")["jabatan_minimal"] == "Staff"
    assert ambil_jenis("jatuh_tempo")["skill"] == ["DATE", "EDATE", "NETWORKDAYS"]


def test_id_tidak_dikenal_ditolak():
    assert not jenis_dikenal("tugas_ngawur")
    with pytest.raises(ValueError):
        ambil_jenis("tugas_ngawur")
    with pytest.raises(ValueError):
        muat_aturan("tugas_ngawur")
    with pytest.raises(ValueError):
        nama_file_template("tugas_ngawur")
    with pytest.raises(ValueError):
        generator.buat_data_tugas("tugas_ngawur", "benih-uji")
    with pytest.raises(GalatTiket):
        terbitkan_tiket("tugas_ngawur", garam="g" * 64)
