"""Tes pemilih tiga tugas harian (7.2, Bagian 5.2): deterministik per
pemain per hari, tanpa jenis sama dua hari berturut-turut, tiap jenis
terbuka muncul minimal sekali dalam tujuh hari, tier tiap slot benar,
plus endpoint POST /tugas/harian.

Aturan penuh diuji dengan kolam buatan 8 jenis (kolam sungguhan baru
3 jenis — aturan "tanpa ulang kemarin" belum bisa berlaku di sana,
lihat test_kolam_kecil).
"""

from datetime import date, timedelta

import pytest
from fastapi.testclient import TestClient

import app.harian as harian
from app.harian import GalatHarian, pilih_tugas_harian, terbitkan_harian
from app.main import buat_app
from app.tiket import periksa_tiket

GARAM_TES = "garam-tes-7-2"
TANGGAL_AWAL = date(2026, 11, 1)

JENIS_BUATAN = [f"jenis_{i}" for i in range(1, 9)]


@pytest.fixture
def kolam_delapan(monkeypatch):
    """Registri buatan: 8 jenis Magang (untuk menguji aturan penuh)."""
    monkeypatch.setattr(harian, "daftar_jenis", lambda: list(JENIS_BUATAN))
    monkeypatch.setattr(
        harian, "ambil_jenis", lambda tid: {"id": tid, "jabatan_minimal": "Magang"}
    )


def _jenis(hari):
    return [t["jenis"] for t in hari["tugas"]]


def test_deterministik_dan_tiga_jenis_berbeda(kolam_delapan):
    a = pilih_tugas_harian("pemain-a", "Magang", 1, GARAM_TES, tanggal="2026-11-15")
    b = pilih_tugas_harian("pemain-a", "Magang", 1, GARAM_TES, tanggal="2026-11-15")
    assert a == b
    assert len(set(_jenis(a))) == 3


def test_30_hari_tanpa_ulang_kemarin_dan_cakupan_7_hari(kolam_delapan):
    hari_ini = []
    for d in range(30):
        tanggal = TANGGAL_AWAL + timedelta(days=d)
        hari = pilih_tugas_harian("pemain-a", "Magang", 2, GARAM_TES, tanggal=tanggal)
        hari_ini.append(set(_jenis(hari)))
    for d in range(1, 30):
        assert not (hari_ini[d] & hari_ini[d - 1]), f"hari {d} mengulang kemarin"
    for d in range(24):
        gabung = set().union(*hari_ini[d : d + 7])
        assert gabung == set(JENIS_BUATAN), f"jendela hari {d} tidak mencakup semua jenis"


def test_pemain_berbeda_hasil_berbeda(kolam_delapan):
    beda = 0
    for d in range(30):
        tanggal = TANGGAL_AWAL + timedelta(days=d)
        a = _jenis(pilih_tugas_harian("pemain-a", "Magang", 1, GARAM_TES, tanggal=tanggal))
        b = _jenis(pilih_tugas_harian("pemain-b", "Magang", 1, GARAM_TES, tanggal=tanggal))
        if a != b:
            beda += 1
    assert beda >= 25, "dua pemain hampir selalu mendapat tugas yang sama"


def test_tier_slot(kolam_delapan):
    def tier(tier_pemain):
        hari = pilih_tugas_harian("pemain-a", "Magang", tier_pemain, GARAM_TES, tanggal="2026-11-15")
        return [(t["slot"], t["tier"]) for t in hari["tugas"]]

    assert tier(1) == [("pemanasan", 1), ("inti", 1), ("tantang", 2)]
    assert tier(2) == [("pemanasan", 1), ("inti", 2), ("tantang", 3)]
    assert tier(3) == [("pemanasan", 2), ("inti", 3), ("tantang", 3)]
    assert tier(5) == [("pemanasan", 2), ("inti", 3), ("tantang", 3)]  # dijepit ke 3


def test_benih_per_tugas_berbeda(kolam_delapan):
    hari = pilih_tugas_harian("pemain-a", "Magang", 1, GARAM_TES, tanggal="2026-11-15")
    benih = [t["benih"] for t in hari["tugas"]]
    assert len(set(benih)) == 3
    assert benih[0].startswith("harian-2026-11-15-pemain-a-")


def test_masukan_tidak_sah_ditolak(kolam_delapan):
    with pytest.raises(GalatHarian):
        pilih_tugas_harian("", "Magang", 1, GARAM_TES, tanggal="2026-11-15")
    with pytest.raises(GalatHarian):
        pilih_tugas_harian("pemain-a", "Direktur Muda", 1, GARAM_TES, tanggal="2026-11-15")
    with pytest.raises(GalatHarian):
        pilih_tugas_harian("pemain-a", "Magang", 0, GARAM_TES, tanggal="2026-11-15")
    with pytest.raises(GalatHarian):
        pilih_tugas_harian("pemain-a", "Magang", 1, GARAM_TES, tanggal="2026-10-31")


def test_kolam_kecil_tetap_jalan_tiga_jenis():
    """Registri sungguhan (8 jenis, 7.9): set harian 3 dari 8 jenis,
    deterministik, tiket sah — aturan tanpa-ulang belum bisa berlaku."""
    a = terbitkan_harian("pemain-a", "Magang", 1, GARAM_TES)
    b = terbitkan_harian("pemain-a", "Magang", 1, GARAM_TES)
    assert a == b
    assert len({t["jenis"] for t in a["tugas"]}) == 3
    assert {t["jenis"] for t in a["tugas"]} <= {
        "absensi",
        "penilaian_magang",
        "rekap_penjualan",
        "stok_gudang",
        "anggaran_acara",
        "bonus_sales",
        "hitung_lembur",
        "harga_jual",
    }
    for t in a["tugas"]:
        muatan = periksa_tiket(t["tiket"], GARAM_TES)
        assert muatan["jenis"] == t["jenis"]
        assert muatan["tier"] == t["tier"]


def _klien():
    return TestClient(buat_app(garam=GARAM_TES, batas_laju_per_menit=30))


def test_endpoint_harian():
    """Endpoint dengan registri sungguhan (3 jenis): tiga tugas + tiket sah,
    panggil dua kali di hari yang sama -> identik."""
    klien = _klien()
    resp = klien.post(
        "/tugas/harian", json={"id_pemain": "pemain-a", "jabatan": "Magang", "tier": 2}
    )
    assert resp.status_code == 200, resp.text
    data = resp.json()
    assert len(data["tugas"]) == 3
    assert [t["slot"] for t in data["tugas"]] == ["pemanasan", "inti", "tantang"]
    assert [t["tier"] for t in data["tugas"]] == [1, 2, 3]
    for t in data["tugas"]:
        muatan = periksa_tiket(t["tiket"], GARAM_TES)
        assert muatan["jenis"] == t["jenis"]
    # Panggil dua kali di hari yang sama -> identik.
    resp2 = klien.post(
        "/tugas/harian", json={"id_pemain": "pemain-a", "jabatan": "Magang", "tier": 2}
    )
    assert resp2.json() == data


def test_endpoint_masukan_tidak_sah():
    klien = _klien()
    resp = klien.post(
        "/tugas/harian", json={"id_pemain": "pemain-a", "jabatan": "Bos Besar", "tier": 1}
    )
    assert resp.status_code == 400
    resp = klien.post(
        "/tugas/harian", json={"id_pemain": "pemain-a", "jabatan": "Magang", "tier": 0}
    )
    assert resp.status_code == 400
    resp = klien.post(
        "/tugas/harian", json={"id_pemain": "", "jabatan": "Magang", "tier": 1}
    )
    assert resp.status_code == 400


# --- 7.3: pemetaan tier pemain ---

def test_tier_awal_wawancara():
    assert harian.tier_awal("pemula") == 1
    assert harian.tier_awal("menengah") == 1
    assert harian.tier_awal("mahir") == 2
    assert harian.tier_awal(None) == 1
    assert harian.tier_awal("asing") == 1


def test_tier_dari_jabatan():
    assert harian.tier_dari_jabatan("Magang") == 1
    assert harian.tier_dari_jabatan("Staff") == 2
    for jabatan in ("Senior", "Supervisor", "Manager", "Direktur"):
        assert harian.tier_dari_jabatan(jabatan) == 3
    with pytest.raises(GalatHarian):
        harian.tier_dari_jabatan("Bos Besar")


def test_tier_pemain_mengambil_yang_terbesar():
    assert harian.tier_pemain("pemula", "Magang") == 1
    assert harian.tier_pemain("mahir", "Magang") == 2
    assert harian.tier_pemain("pemula", "Staff") == 2
    assert harian.tier_pemain("mahir", "Staff") == 2
    assert harian.tier_pemain("pemula", "Senior") == 3
    assert harian.tier_pemain("mahir", "Direktur") == 3


# --- 8.8: tawaran Tantangan batas waktu (satu per hari) ---


def test_tawaran_tantangan_deterministik(kolam_delapan):
    a = harian.tawaran_tantangan(GARAM_TES, "pemain-a", "2026-11-15", {"pemanasan": 1, "inti": 1, "tantang": 2})
    b = harian.tawaran_tantangan(GARAM_TES, "pemain-a", "2026-11-15", {"pemanasan": 1, "inti": 1, "tantang": 2})
    assert a == b
    assert a["slot"] in harian.SLOT
    assert a["jenis"] in harian.JENIS_TANTANGAN
    assert a["biaya_energi"] == 20
    assert a["pengali"] == harian.PENGALI_TANTANGAN[a["jenis"]]
    # 8.9: pemain-a hari itu mendapat tanpa_hint — batas null.
    # 8.10: undian jenis kini dari 3 jenis, pemain-a tetap
    # tanpa_hint; hitung-ulang kini butuh tier slotnya (tantang=2).
    assert a["jenis"] == "tanpa_hint"
    assert a["batas_menit"] is None
    assert harian.jenis_tantangan_hari_ini(GARAM_TES, "pemain-a", "2026-11-15", 2) == a["jenis"]


def test_tawaran_tantangan_batas_waktu(kolam_delapan):
    # 8.10: pemain-c kini tanpa_hint (undian dari 3 jenis), jadi
    # tes batas memakai pemain-f — batas_waktu di ketiga susunan
    # tier (slot inti), batas menurut tier slotnya.
    assert harian.tawaran_tantangan(GARAM_TES, "pemain-f", "2026-11-15", {"pemanasan": 1, "inti": 1, "tantang": 1})["batas_menit"] == 30
    assert harian.tawaran_tantangan(GARAM_TES, "pemain-f", "2026-11-15", {"pemanasan": 3, "inti": 3, "tantang": 3})["batas_menit"] == 10
    campur = harian.tawaran_tantangan(GARAM_TES, "pemain-f", "2026-11-15", {"pemanasan": 1, "inti": 2, "tantang": 3})
    assert campur["jenis"] == "batas_waktu"
    assert campur["pengali"] == 1.5
    assert campur["batas_menit"] in (30, 20, 10)


def test_tawaran_tantangan_data_besar(kolam_delapan):
    # 8.10: pemain-g mendapat data_besar — batas null, pengali 1,3;
    # hitung-ulang dengan tier slotnya cocok.
    tawaran = harian.tawaran_tantangan(GARAM_TES, "pemain-g", "2026-11-15", {"pemanasan": 1, "inti": 1, "tantang": 2})
    assert tawaran["jenis"] == "data_besar"
    assert tawaran["slot"] == "pemanasan"
    assert tawaran["batas_menit"] is None
    assert tawaran["pengali"] == 1.3
    assert harian.jenis_tantangan_hari_ini(GARAM_TES, "pemain-g", "2026-11-15", 1) == "data_besar"
    # Tugas tier 3 tidak pernah ditawari data_besar (tidak ada
    # tier di atasnya) — berapa pun pemainnya.
    for pid in ["pemain-a", "pemain-c", "pemain-f", "pemain-g", "pemain-api-89", "uji_89c"]:
        jenis_t3 = harian.tawaran_tantangan(GARAM_TES, pid, "2026-11-15", {"pemanasan": 3, "inti": 3, "tantang": 3})["jenis"]
        assert jenis_t3 in ("batas_waktu", "tanpa_hint")


def test_jenis_tantangan_mungkin_perbaiki_file_rusak():
    # 8.11: perbaiki_file_rusak hanya untuk jenis yang cocok
    # (tabel data) — dan tidak butuh tier di atasnya, jadi tier 3
    # pun bisa; jenis tidak dikenal / None -> tidak ditawari.
    assert "perbaiki_file_rusak" in harian._jenis_tantangan_mungkin(1, "rekap_penjualan")
    assert "perbaiki_file_rusak" in harian._jenis_tantangan_mungkin(3, "stok_gudang")
    assert "data_besar" not in harian._jenis_tantangan_mungkin(3, "stok_gudang")
    assert "perbaiki_file_rusak" not in harian._jenis_tantangan_mungkin(1, "absensi")
    assert "perbaiki_file_rusak" not in harian._jenis_tantangan_mungkin(1, "penilaian_magang")
    assert "perbaiki_file_rusak" not in harian._jenis_tantangan_mungkin(1, "rapikan_teks")
    assert "perbaiki_file_rusak" not in harian._jenis_tantangan_mungkin(1, "jatuh_tempo")
    assert "perbaiki_file_rusak" not in harian._jenis_tantangan_mungkin(1, None)
    assert len(harian._jenis_tantangan_mungkin(1, "anggaran_acara")) == 4
    assert len(harian._jenis_tantangan_mungkin(3, "absensi")) == 2


def test_tawaran_tantangan_perbaiki_file_rusak():
    # 8.11: pemain-b mendapat perbaiki_file_rusak (slot pemanasan,
    # bonus_sales) — batas null, pengali 1,6; tawaran dan
    # hitung-ulang dengan tier + jenis tugasnya cocok. (Tanpa
    # kolam buatan: jenis buatan tidak ada yang cocok, jadi
    # perbaiki tidak pernah muncul di sana.)
    hari = pilih_tugas_harian("pemain-b", "Magang", 1, GARAM_TES, tanggal="2026-11-15")
    tawaran = hari["tantangan"]
    assert tawaran["jenis"] == "perbaiki_file_rusak"
    assert tawaran["batas_menit"] is None
    assert tawaran["pengali"] == 1.6
    assert tawaran["biaya_energi"] == 20
    tugas_tawar = [t for t in hari["tugas"] if t["slot"] == tawaran["slot"]][0]
    assert harian.jenis_tantangan_hari_ini(
        GARAM_TES, "pemain-b", "2026-11-15", tugas_tawar["tier"], tugas_tawar["jenis"]
    ) == "perbaiki_file_rusak"
    # pemain-g juga perbaiki (pemanasan, rekap_penjualan).
    hari_g = pilih_tugas_harian("pemain-g", "Magang", 1, GARAM_TES, tanggal="2026-11-15")
    assert hari_g["tantangan"]["jenis"] == "perbaiki_file_rusak"
    # Tugas yang tidak cocok tidak pernah dapat perbaiki —
    # pemain-a ditawari penilaian_magang (tantang) hari itu.
    hari_a = pilih_tugas_harian("pemain-a", "Magang", 1, GARAM_TES, tanggal="2026-11-15")
    assert hari_a["tantangan"]["jenis"] != "perbaiki_file_rusak"


def test_harian_memuat_tantangan(kolam_delapan):
    hari = pilih_tugas_harian("pemain-a", "Magang", 1, GARAM_TES, tanggal="2026-11-15")
    tawaran = hari["tantangan"]
    assert tawaran["slot"] in harian.SLOT
    slot_tier = {t["slot"]: t["tier"] for t in hari["tugas"]}
    if tawaran["jenis"] == "batas_waktu":
        assert tawaran["batas_menit"] == harian.BATAS_WAKTU_MENIT[slot_tier[tawaran["slot"]]]
    else:
        assert tawaran["batas_menit"] is None
    assert tawaran["jenis"] in harian.JENIS_TANTANGAN
    assert tawaran["pengali"] == harian.PENGALI_TANTANGAN[tawaran["jenis"]]
    assert tawaran["biaya_energi"] == 20


def test_terbitkan_harian_memuat_tantangan():
    terbit = terbitkan_harian("pemain-a", "Magang", 1, GARAM_TES)
    assert terbit["tantangan"]["jenis"] in harian.JENIS_TANTANGAN
    assert terbit["tantangan"]["pengali"] == harian.PENGALI_TANTANGAN[terbit["tantangan"]["jenis"]]
    assert terbit["tantangan"]["slot"] in harian.SLOT
