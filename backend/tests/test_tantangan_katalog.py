"""Tes jalur pengerjaan tantangan, langkah 2 + 3: tiket tantangan
katalog (7 hari) + POST /tantangan/ambil + GET /tantangan/diambil
+ GET /tantangan/template (file .xlsx dari folder repo,
byte-identik, attachment dengan nama file asli).

Ambil pertama memotong energi server (dipulihkan dulu dari cap
waktu, +1/5 menit seperti frontend 8.7); ambil ulang gratis
(tiket baru, tanpa potong); tamu ditolak (401); kode tidak
dikenal 400; sudah selesai 409; energi kurang 403.
"""

import json
import sqlite3
from datetime import datetime, timedelta, timezone

import pytest
from fastapi.testclient import TestClient
from openpyxl import Workbook

import app.main as main_mod
from app.main import buat_app
from app.tiket import (
    GalatTiket,
    periksa_tiket_tantangan_katalog,
    terbitkan_tiket_tantangan_katalog,
)

GARAM_TES = "garam-tes-jalur-2"
KINI = datetime(2026, 12, 1, 7, 0, 0, tzinfo=timezone.utc)


@pytest.fixture
def jalur_db(tmp_path, monkeypatch):
    jalur = tmp_path / "uji.db"
    monkeypatch.setenv("OFFICE_QUEST_DB", str(jalur))
    return jalur


@pytest.fixture
def klien(jalur_db):
    with TestClient(buat_app(garam=GARAM_TES)) as c:
        yield c


def _token(klien, nama="wibi"):
    jawaban = klien.post(
        "/akun/daftar", json={"nama_akun": nama, "kata_sandi": "rahasia123"}
    )
    assert jawaban.status_code == 201, jawaban.text
    return jawaban.json()["token"]


def _kepala(token):
    return {"Authorization": f"Bearer {token}"}


def _atur_energi(jalur_db, akun_id, energi, cap):
    conn = sqlite3.connect(str(jalur_db))
    conn.execute(
        "UPDATE progres SET energi = ?, energi_dihitung_pada = ? WHERE akun_id = ?",
        (energi, cap, akun_id),
    )
    conn.commit()
    conn.close()


def _id_akun(jalur_db, nama="wibi"):
    conn = sqlite3.connect(str(jalur_db))
    baris = conn.execute(
        "SELECT id FROM akun WHERE nama_akun = ?", (nama,)
    ).fetchone()
    conn.close()
    return baris[0]


# --- Tiket katalog ---


def test_tiket_katalog_berlaku_tujuh_hari():
    tiket = terbitkan_tiket_tantangan_katalog("M-01", GARAM_TES, sekarang=KINI)
    muatan = periksa_tiket_tantangan_katalog(tiket, GARAM_TES, sekarang=KINI)
    assert muatan["kode"] == "M-01"
    assert muatan["diterbitkan"] == "2026-12-01T07:00:00Z"
    assert muatan["kedaluwarsa"] == "2026-12-08T07:00:00Z"
    # Masih sah 6 hari kemudian, kedaluwarsa 7 hari kemudian.
    periksa_tiket_tantangan_katalog(tiket, GARAM_TES, sekarang=KINI + timedelta(days=6))
    with pytest.raises(GalatTiket) as e:
        periksa_tiket_tantangan_katalog(
            tiket, GARAM_TES, sekarang=KINI + timedelta(days=7, seconds=1)
        )
    assert e.value.kode == "tiket_kedaluwarsa"


def test_tiket_katalog_dipalsu_ditolak():
    tiket = terbitkan_tiket_tantangan_katalog("M-01", GARAM_TES, sekarang=KINI)
    palsu = tiket[:-2] + ("AA" if tiket[-2:] != "AA" else "BB")
    with pytest.raises(GalatTiket) as e:
        periksa_tiket_tantangan_katalog(palsu, GARAM_TES, sekarang=KINI)
    assert e.value.kode in ("tiket_rusak", "tiket_tidak_sah")


def test_tiket_katalog_kode_kosong_ditolak():
    with pytest.raises(GalatTiket):
        terbitkan_tiket_tantangan_katalog("  ", GARAM_TES, sekarang=KINI)


# --- Endpoint ambil ---


def test_ambil_pertama_potong_energi_dan_terbitkan_tiket(klien):
    token = _token(klien)
    jawaban = klien.post(
        "/tantangan/ambil", json={"kode": "M-01"}, headers=_kepala(token)
    )
    assert jawaban.status_code == 200, jawaban.text
    isi = jawaban.json()
    assert isi["kode"] == "M-01"
    assert isi["tingkat"] == "Mudah"
    assert isi["energi"] == 90
    assert isi["energi_dipotong"] == 10
    assert isi["tiket"]
    muatan = periksa_tiket_tantangan_katalog(isi["tiket"], GARAM_TES)
    assert muatan["kode"] == "M-01"
    assert muatan["kedaluwarsa"] == isi["kedaluwarsa"]


def test_ambil_ekstra_sulit_potong_40(klien):
    token = _token(klien)
    jawaban = klien.post(
        "/tantangan/ambil", json={"kode": "X-25"}, headers=_kepala(token)
    )
    assert jawaban.status_code == 200, jawaban.text
    assert jawaban.json()["energi"] == 60
    assert jawaban.json()["energi_dipotong"] == 40


def test_ambil_ulang_gratis_tiket_baru(klien):
    token = _token(klien)
    pertama = klien.post(
        "/tantangan/ambil", json={"kode": "S-07"}, headers=_kepala(token)
    )
    assert pertama.status_code == 200
    assert pertama.json()["energi"] == 80
    kedua = klien.post(
        "/tantangan/ambil", json={"kode": "S-07"}, headers=_kepala(token)
    )
    assert kedua.status_code == 200, kedua.text
    assert kedua.json()["energi"] == 80
    assert kedua.json()["energi_dipotong"] == 0
    # Tiket ambil ulang sah untuk kode yang sama (bila diterbitkan
    # dalam detik yang sama isinya memang identik — muatannya hanya
    # kode + waktu detik; yang penting keduanya sah).
    muatan_kedua = periksa_tiket_tantangan_katalog(kedua.json()["tiket"], GARAM_TES)
    assert muatan_kedua["kode"] == "S-07"


def test_ambil_tanpa_masuk_ditolak(klien):
    jawaban = klien.post("/tantangan/ambil", json={"kode": "M-01"})
    assert jawaban.status_code == 401
    assert jawaban.json()["detail"]["kode"] in ("belum_masuk", "sesi_tidak_sah", "sesi_kedaluwarsa")


def test_ambil_kode_tidak_dikenal_ditolak(klien):
    token = _token(klien)
    jawaban = klien.post(
        "/tantangan/ambil", json={"kode": "Z-99"}, headers=_kepala(token)
    )
    assert jawaban.status_code == 400
    assert jawaban.json()["detail"]["kode"] == "tantangan_tidak_dikenal"


def test_ambil_energi_kurang_ditolak_tanpa_potong(klien, jalur_db):
    token = _token(klien)
    akun_id = _id_akun(jalur_db)
    _atur_energi(jalur_db, akun_id, 5, datetime.now(timezone.utc).isoformat())
    jawaban = klien.post(
        "/tantangan/ambil", json={"kode": "M-01"}, headers=_kepala(token)
    )
    assert jawaban.status_code == 403
    assert jawaban.json()["detail"]["kode"] == "energi_kurang"
    assert jawaban.json()["detail"]["biaya"] == 10
    assert jawaban.json()["detail"]["energi"] == 5
    # Tidak ada baris diambil (coba lagi sesudah energi pulih tetap bisa).
    daftar = klien.get("/tantangan/diambil", headers=_kepala(token))
    assert daftar.json()["diambil"] == []


def test_ambil_pulihkan_energi_dari_cap_dulu(klien, jalur_db):
    token = _token(klien)
    akun_id = _id_akun(jalur_db)
    # Energi 50, cap 30 menit lalu (dari jam mesin saat tes jalan)
    # -> pulih +6 (30 mnt / 5 mnt), lalu potong 10 -> 46.
    cap = (datetime.now(timezone.utc) - timedelta(minutes=30)).isoformat()
    _atur_energi(jalur_db, akun_id, 50, cap)
    jawaban = klien.post(
        "/tantangan/ambil", json={"kode": "M-01"}, headers=_kepala(token)
    )
    assert jawaban.status_code == 200, jawaban.text
    assert jawaban.json()["energi"] == 46
    assert jawaban.json()["energi_dipotong"] == 10


def test_ambil_sudah_selesai_ditolak(klien, jalur_db):
    token = _token(klien)
    akun_id = _id_akun(jalur_db)
    conn = sqlite3.connect(str(jalur_db))
    conn.execute(
        "INSERT INTO tantangan_selesai (akun_id, tantangan_id, skor, selesai_pada)"
        " VALUES (?, 'M-01', 85, '2026-12-01T07:00:00+00:00')",
        (akun_id,),
    )
    conn.commit()
    conn.close()
    jawaban = klien.post(
        "/tantangan/ambil", json={"kode": "M-01"}, headers=_kepala(token)
    )
    assert jawaban.status_code == 409
    assert jawaban.json()["detail"]["kode"] == "tantangan_sudah_selesai"


# --- Endpoint daftar diambil ---


def test_diambil_mendaftar_yang_diambil_saja(klien):
    token = _token(klien)
    assert klien.post(
        "/tantangan/ambil", json={"kode": "M-01"}, headers=_kepala(token)
    ).status_code == 200
    assert klien.post(
        "/tantangan/ambil", json={"kode": "X-25"}, headers=_kepala(token)
    ).status_code == 200
    jawaban = klien.get("/tantangan/diambil", headers=_kepala(token))
    assert jawaban.status_code == 200, jawaban.text
    daftar = jawaban.json()["diambil"]
    assert [e["kode"] for e in daftar] == ["M-01", "X-25"]
    assert daftar[0]["judul"] == "Lembur Pertama: Rekap Penjualan Hari Ini"
    assert daftar[0]["pemberi"] == "Pak Bima"
    assert daftar[0]["tingkat"] == "Mudah"
    assert daftar[0]["hadiah_koin"] == 500
    assert daftar[0]["skor_minimum"] == 70
    assert daftar[0]["energi_dipotong"] == 10
    assert daftar[1]["item_eksklusif"] == "EKS-16 Lencana Legenda Kantor"
    assert daftar[1]["memerlukan_grafik"] is True


def test_diambil_tanpa_masuk_ditolak(klien):
    jawaban = klien.get("/tantangan/diambil")
    assert jawaban.status_code == 401


def test_diambil_kosong_awal(klien):
    token = _token(klien)
    jawaban = klien.get("/tantangan/diambil", headers=_kepala(token))
    assert jawaban.status_code == 200
    assert jawaban.json()["diambil"] == []


def test_pembatas_laju_tantangan(jalur_db):
    with TestClient(buat_app(garam=GARAM_TES, batas_laju_per_menit=3)) as klien:
        token = _token(klien)
        # Daftar (1) + ambil (2) + ambil (3) lolos; ambil ke-3 -> 429.
        assert klien.post(
            "/tantangan/ambil", json={"kode": "M-01"}, headers=_kepala(token)
        ).status_code == 200
        assert klien.post(
            "/tantangan/ambil", json={"kode": "M-02"}, headers=_kepala(token)
        ).status_code == 200
        jawaban = klien.post(
            "/tantangan/ambil", json={"kode": "M-03"}, headers=_kepala(token)
        )
        assert jawaban.status_code == 429
        assert jawaban.json()["kode"] == "terlalu_sering"


# --- GET /tantangan/template (langkah 3) ---


@pytest.fixture
def klien_template(tmp_path, monkeypatch, jalur_db):
    """Aplikasi dengan _DIR_CONTENT palsu: katalog mini (satu entri
    T-01) + folder tantangan berisi satu .xlsx asli. Mengembalikan
    (klien, isi_bytes_file, jalur_file)."""
    akar = tmp_path / "repo"
    konten = akar / "content"
    (konten / "tantangan").mkdir(parents=True)
    entri = {
        "kode": "T-01",
        "judul": "Tes Template",
        "pemberi": "Pak Bima",
        "tingkat": "Mudah",
        "hadiah_koin": 500,
        "skor_minimum": 70,
        "item_eksklusif": None,
        "memerlukan_grafik": False,
        "slug": "tantangan-tes-t-01",
        "xlsx": "t-01-tes.xlsx",
    }
    (konten / "tantangan" / "katalog.json").write_text(
        json.dumps([entri]), encoding="utf-8"
    )
    folder = akar / "tantangan-tes-t-01"
    folder.mkdir(parents=True)
    wb = Workbook()
    ws = wb.active
    ws.title = "Instruksi"
    ws["A1"] = "T-01 — Tes"
    data = wb.create_sheet("Data")
    data["A1"] = 123
    data["B2"] = "teks"
    jalan = folder / "t-01-tes.xlsx"
    wb.save(jalan)
    isi = jalan.read_bytes()
    monkeypatch.setattr(main_mod, "_DIR_CONTENT", konten)
    with TestClient(buat_app(garam=GARAM_TES)) as c:
        yield c, isi, jalan


def test_template_tantangan_byte_identik(klien_template):
    klien, isi, _jalan = klien_template
    tiket = terbitkan_tiket_tantangan_katalog("T-01", GARAM_TES, sekarang=KINI)
    jawaban = klien.get(f"/tantangan/template?tiket={tiket}")
    assert jawaban.status_code == 200, jawaban.text
    assert jawaban.content == isi
    assert (
        jawaban.headers["content-type"]
        == "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    assert (
        jawaban.headers["content-disposition"]
        == 'attachment; filename="t-01-tes.xlsx"'
    )


def test_template_tantangan_tiket_palsu_403(klien_template):
    klien, _isi, _jalan = klien_template
    tiket = terbitkan_tiket_tantangan_katalog("T-01", GARAM_TES, sekarang=KINI)
    palsu = tiket[:-1] + ("A" if tiket[-1] != "A" else "B")
    jawaban = klien.get(f"/tantangan/template?tiket={palsu}")
    assert jawaban.status_code == 403
    assert jawaban.json()["detail"]["kode"] in ("tiket_rusak", "tiket_tidak_sah")


def test_template_tantangan_kedaluwarsa_410(klien_template):
    klien, _isi, _jalan = klien_template
    lama = KINI - timedelta(days=9)
    tiket = terbitkan_tiket_tantangan_katalog("T-01", GARAM_TES, sekarang=lama)
    jawaban = klien.get(f"/tantangan/template?tiket={tiket}")
    assert jawaban.status_code == 410
    assert jawaban.json()["detail"]["kode"] == "tiket_kedaluwarsa"


def test_template_tantangan_kode_tidak_dikenal_400(klien_template):
    klien, _isi, _jalan = klien_template
    tiket = terbitkan_tiket_tantangan_katalog("ZZ-99", GARAM_TES, sekarang=KINI)
    jawaban = klien.get(f"/tantangan/template?tiket={tiket}")
    assert jawaban.status_code == 400
    assert jawaban.json()["detail"]["kode"] == "tantangan_tidak_dikenal"


def test_template_tantangan_file_hilang_503(klien_template):
    klien, _isi, jalan = klien_template
    jalan.unlink()
    tiket = terbitkan_tiket_tantangan_katalog("T-01", GARAM_TES, sekarang=KINI)
    jawaban = klien.get(f"/tantangan/template?tiket={tiket}")
    assert jawaban.status_code == 503
    assert jawaban.json()["detail"]["kode"] == "template_tidak_tersedia"
