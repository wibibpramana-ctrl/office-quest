"""Tes penilaian tantangan katalog (langkah 4): tipe cek 'teks',
nilai literal (termasuk string angka), range, dan sheet yang hilang."""
from io import BytesIO

import pytest
from openpyxl import Workbook, load_workbook

from app.checker import muat_aturan_tantangan, periksa_tantangan_bytes


def buat_xlsx(nilai):
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    for alamat, v in nilai.items():
        ws[alamat] = v
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


ATURAN = {
    "tugas": "T-01",
    "pass": 70,
    "checks": [
        {"type": "value", "sheet": "Data", "cell": "A1", "nilai": 10,
         "points": 40, "label": "angka"},
        {"type": "value", "sheet": "Data", "cell": "A2", "nilai": "20",
         "points": 10, "label": "angka dari string"},
        {"type": "teks", "sheet": "Data", "cell": "B1", "nilai": "Ambil",
         "points": 20, "label": "teks"},
        {"type": "teks", "sheet": "Data", "cell": "B2", "nilai": "Tutup",
         "points": 10, "label": "teks spasi"},
        {"type": "value", "sheet": "Data", "range": "C1:C3",
         "nilai": [1, 2, 3], "points": 20, "label": "range"},
    ],
}


def test_terisi_penuh_skor_100():
    data = buat_xlsx({"A1": 10, "A2": 20, "B1": "ambil", "B2": "  Tutup ",
                      "C1": 1, "C2": 2, "C3": 3})
    hasil = periksa_tantangan_bytes(data, ATURAN)
    assert hasil["skor"] == 100
    assert hasil["lulus"] is True
    assert all(c["lulus"] for c in hasil["centang"])


def test_template_kosong_skor_0():
    data = buat_xlsx({})
    hasil = periksa_tantangan_bytes(data, ATURAN)
    assert hasil["skor"] == 0
    assert hasil["lulus"] is False


def test_teks_salah_dan_angka_salah_tidak_lolos():
    data = buat_xlsx({"A1": 10, "A2": 20, "B1": "Tahan", "B2": "Tutup",
                      "C1": 1, "C2": 2, "C3": 3})
    hasil = periksa_tantangan_bytes(data, ATURAN)
    assert hasil["skor"] == 80  # hanya cek teks B1 yang gagal
    assert hasil["centang"][2]["lulus"] is False


def test_sheet_tidak_ada_gagal_bukan_error():
    wb = Workbook()
    ws = wb.active
    ws.title = "Lain"
    ws["A1"] = 10
    buf = BytesIO()
    wb.save(buf)
    hasil = periksa_tantangan_bytes(buf.getvalue(), ATURAN)
    assert hasil["skor"] == 0


def test_muat_aturan_tantangan_menolak_kode_jahat():
    with pytest.raises(ValueError):
        muat_aturan_tantangan("../x")
    with pytest.raises(ValueError):
        muat_aturan_tantangan("")


def test_muat_aturan_tantangan_file_tidak_ada():
    with pytest.raises((FileNotFoundError, OSError)):
        muat_aturan_tantangan("ZZ-99")


ATURAN_BARU = {
    "tugas": "T-02",
    "pass": 70,
    "checks": [
        {"type": "teks_tepat", "sheet": "Data", "cell": "A1", "nilai": "Nama",
         "points": 50, "label": "judul persis"},
        {"type": "kosong", "sheet": "Data", "range": "B1:B3",
         "points": 50, "label": "baris dihapus"},
    ],
}


def test_teks_tepat_peka_huruf_dan_spasi():
    data = buat_xlsx({"A1": "Nama", "B1": None, "B2": None, "B3": None})
    assert periksa_tantangan_bytes(data, ATURAN_BARU)["skor"] == 100
    # huruf kecil / spasi ujung gagal pada teks_tepat (lolos pada teks biasa)
    assert periksa_tantangan_bytes(
        buat_xlsx({"A1": "nama"}), ATURAN_BARU
    )["skor"] == 50
    assert periksa_tantangan_bytes(
        buat_xlsx({"A1": "Nama "}), ATURAN_BARU
    )["skor"] == 50


def test_kosong_menuntut_sel_benar_kosong():
    data = buat_xlsx({"A1": "Nama"})
    assert periksa_tantangan_bytes(data, ATURAN_BARU)["skor"] == 100
    # satu sel terisi -> cek kosong gagal
    data = buat_xlsx({"A1": "Nama", "B2": "sisa"})
    assert periksa_tantangan_bytes(data, ATURAN_BARU)["skor"] == 50
    # rumus yang hasilnya kosong tetap dihitung terisi
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws["A1"] = "Nama"
    ws["B1"] = "=1-1"
    buf = BytesIO()
    wb.save(buf)
    assert periksa_tantangan_bytes(buf.getvalue(), ATURAN_BARU)["skor"] == 50


# --- data_tantangan_diubah ---

from app.checker import data_tantangan_diubah


def _template_tantangan():
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    ws["A1"] = 123  # sel sumber angka
    ws["B2"] = "teks"  # sel sumber teks
    ws["D1"] = "=A1*2"  # sel sumber berumus (tanpa cache)
    ws["C1"] = None  # sel jawaban (kosong di template)
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


ATURAN_UBAH = {
    "tugas": "T-03",
    "pass": 70,
    "checks": [
        {"type": "value", "sheet": "Data", "cell": "C1", "nilai": 100,
         "points": 100, "label": "Total"},
    ],
}


def test_data_tantangan_diubah_hanya_jawaban_tidak_diubah():
    template = _template_tantangan()
    wb = load_workbook(BytesIO(template))
    wb["Data"]["C1"] = 100
    buf = BytesIO()
    wb.save(buf)
    assert data_tantangan_diubah(template, buf.getvalue(), ATURAN_UBAH) is False


def test_data_tantangan_diubah_angka_sumber_diubah():
    template = _template_tantangan()
    wb = load_workbook(BytesIO(template))
    wb["Data"]["A1"] = 999
    buf = BytesIO()
    wb.save(buf)
    assert data_tantangan_diubah(template, buf.getvalue(), ATURAN_UBAH) is True


def test_data_tantangan_diubah_teks_sumber_diubah_dan_dihapus():
    template = _template_tantangan()
    wb = load_workbook(BytesIO(template))
    wb["Data"]["B2"] = "lain"
    buf = BytesIO()
    wb.save(buf)
    assert data_tantangan_diubah(template, buf.getvalue(), ATURAN_UBAH) is True
    wb = load_workbook(BytesIO(template))
    wb["Data"]["B2"] = None
    buf = BytesIO()
    wb.save(buf)
    assert data_tantangan_diubah(template, buf.getvalue(), ATURAN_UBAH) is True


def test_data_tantangan_diubah_rumus_sumber_diubah():
    template = _template_tantangan()
    wb = load_workbook(BytesIO(template))
    wb["Data"]["D1"] = "=A1*3"
    buf = BytesIO()
    wb.save(buf)
    assert data_tantangan_diubah(template, buf.getvalue(), ATURAN_UBAH) is True


def test_data_tantangan_diubah_nilai_cache_rumus_diabaikan():
    # File pemain dari Excel/Sheets menyimpan nilai cache rumus
    # (D1 = 246); rumusnya sama dengan template -> bukan diubah.
    # openpyxl tidak menulis cache, jadi sisipkan <v> langsung ke
    # XML sheet-nya.
    import zipfile

    template = _template_tantangan()
    masuk = BytesIO(template)
    keluar = BytesIO()
    with zipfile.ZipFile(masuk) as zin, zipfile.ZipFile(
        keluar, "w", zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/worksheets/sheet1.xml":
                teks = data.decode("utf-8")
                assert "<f>A1*2</f>" in teks
                teks = teks.replace(
                    "<f>A1*2</f>", "<f>A1*2</f><v>246</v>", 1
                )
                data = teks.encode("utf-8")
            zout.writestr(item, data)
    assert data_tantangan_diubah(template, keluar.getvalue(), ATURAN_UBAH) is False


def test_data_tantangan_diubah_sheet_hilang_dan_sheet_tambahan():
    template = _template_tantangan()
    # Sheet "Data" diganti namanya -> file pemain tidak punya sheet itu.
    wb = load_workbook(BytesIO(template))
    wb["Data"].title = "Lain"
    buf = BytesIO()
    wb.save(buf)
    assert data_tantangan_diubah(template, buf.getvalue(), ATURAN_UBAH) is True
    wb = load_workbook(BytesIO(template))
    wb.create_sheet("Catatan")["A1"] = "coretan pemain"
    buf = BytesIO()
    wb.save(buf)
    assert data_tantangan_diubah(template, buf.getvalue(), ATURAN_UBAH) is False
