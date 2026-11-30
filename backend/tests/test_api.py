"""Tes ujung ke ujung API (3.7): tiket -> template -> periksa,
plus kode galat 400/403/410/413/415/429, CORS hanya Pages,
dan log tanpa isi file.
"""

import io
import logging
from datetime import datetime, timezone
from pathlib import Path

from fastapi.testclient import TestClient
from openpyxl import Workbook, load_workbook

from app.main import buat_app
from app.template import template_ke_bytes
from app.tiket import data_untuk_tiket, periksa_tiket, terbitkan_tiket, turunkan_seed

GARAM_TES = "garam-tes-3-7"
FIXTURES = Path(__file__).resolve().parent / "fixtures"


def _klien(batas_laju=30):
    return TestClient(buat_app(garam=GARAM_TES, batas_laju_per_menit=batas_laju))


def _minta_tiket(klien, jenis="rekap_penjualan", **extra):
    resp = klien.post("/tugas/tiket", json={"jenis": jenis, **extra})
    assert resp.status_code == 200, resp.text
    return resp.json()


def _bangun_jawaban_manual(tugas, aoa):
    """File jawaban berisi nilai saja (tanpa rumus) dari AOA data tiket."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    for r, baris in enumerate(aoa, start=1):
        for c, nilai in enumerate(baris, start=1):
            if nilai is not None:
                ws.cell(row=r, column=c, value=nilai)
    if tugas == "rekap_penjualan":
        total = []
        for r in range(2, 12):
            nilai = aoa[r - 1][1] * aoa[r - 1][2]
            ws.cell(row=r, column=4, value=nilai)
            total.append(nilai)
        ws.cell(row=12, column=4, value=sum(total))
        ws.cell(row=13, column=4, value=sum(total) / len(total))
    elif tugas == "absensi":
        for r in range(2, 12):
            for ci, kriteria in enumerate(["H", "I", "A"]):
                ws.cell(row=r, column=7 + ci, value=sum(1 for v in aoa[r - 1][1:6] if v == kriteria))
        for ci in range(3):
            ws.cell(row=12, column=7 + ci, value=sum(ws.cell(row=r, column=7 + ci).value for r in range(2, 12)))
    elif tugas == "penilaian_magang":
        for r in range(2, 12):
            rata = (aoa[r - 1][1] + aoa[r - 1][2]) / 2
            ws.cell(row=r, column=4, value=rata)
            ws.cell(row=r, column=5, value="Lulus" if rata >= 75 else "Remedial")
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _periksa(klien, tiket, data, nama="jawaban.xlsx"):
    return klien.post("/periksa", data={"tiket": tiket}, files={"file": (nama, data)})


def test_sehat():
    assert _klien().get("/sehat").json() == {"status": "ok"}


def test_tiket_parameter_brief():
    hasil = _minta_tiket(_klien(), "rekap_penjualan", id_pemain="pemain-1")
    assert hasil["jenis"] == "rekap_penjualan"
    assert hasil["tier"] == 1
    assert hasil["kedaluwarsa"]
    assert hasil["parameter_brief"] == {"jumlah": 10, "deadline": "Kirim sebelum jam 5"}
    hasil2 = _minta_tiket(_klien(), "absensi")
    assert hasil2["parameter_brief"] == {"jumlah": 10, "deadline": None}


def test_tiket_pemain_sama_hari_sama_data_sama():
    klien = _klien()
    t1 = _minta_tiket(klien, "absensi", id_pemain="pemain-7")
    t2 = _minta_tiket(klien, "absensi", id_pemain="pemain-7")
    m1 = periksa_tiket(t1["tiket"], GARAM_TES)
    m2 = periksa_tiket(t2["tiket"], GARAM_TES)
    assert m1["benih"] == m2["benih"]
    assert data_untuk_tiket(m1, GARAM_TES) == data_untuk_tiket(m2, GARAM_TES)


def test_tiket_jenis_tidak_dikenal_400():
    resp = _klien().post("/tugas/tiket", json={"jenis": "tugas_asing"})
    assert resp.status_code == 400


def test_template_ujung_ke_ujung():
    klien = _klien()
    hasil = _minta_tiket(klien, "rekap_penjualan", benih="benih-e2e")
    resp = klien.get("/tugas/template", params={"tiket": hasil["tiket"]})
    assert resp.status_code == 200
    assert resp.headers["content-type"].startswith(
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
    assert "Template Rekap Penjualan Mingguan.xlsx" in resp.headers["content-disposition"]
    wb = load_workbook(io.BytesIO(resp.content), data_only=True)
    assert wb.sheetnames == ["Data"]
    ws = wb["Data"]
    assert ws.max_row == 13
    muatan = periksa_tiket(hasil["tiket"], GARAM_TES)
    aoa = data_untuk_tiket(muatan, GARAM_TES)
    assert ws.cell(row=2, column=1).value == aoa[1][0]
    assert ws.cell(row=2, column=2).value == aoa[1][1]


def test_template_tiket_palsu_403_dan_kedaluwarsa_410():
    klien = _klien()
    hasil = _minta_tiket(klien, "absensi")
    palsu = hasil["tiket"][:-1] + ("A" if hasil["tiket"][-1] != "A" else "B")
    assert klien.get("/tugas/template", params={"tiket": palsu}).status_code == 403
    kemarin = datetime(2026, 11, 25, 3, 0, 0, tzinfo=timezone.utc)
    lama = terbitkan_tiket("absensi", GARAM_TES, sekarang=kemarin)
    assert klien.get("/tugas/template", params={"tiket": lama}).status_code == 410


def test_periksa_manual_70_ketiga_tugas():
    klien = _klien()
    for tugas in ("rekap_penjualan", "absensi", "penilaian_magang"):
        hasil = _minta_tiket(klien, tugas, benih=f"benih-{tugas}")
        muatan = periksa_tiket(hasil["tiket"], GARAM_TES)
        data = _bangun_jawaban_manual(tugas, data_untuk_tiket(muatan, GARAM_TES))
        resp = _periksa(klien, hasil["tiket"], data)
        assert resp.status_code == 200, resp.text
        body = resp.json()
        assert body["skor"] == 70, (tugas, body)
        assert body["lulus"] is True
        assert body["kode"] == ["hard"]
        assert body["batas_waktu"] == "ok"


def test_periksa_template_kosong_skor_5():
    klien = _klien()
    hasil = _minta_tiket(klien, "rekap_penjualan", benih="benih-kosong")
    template = klien.get("/tugas/template", params={"tiket": hasil["tiket"]}).content
    resp = _periksa(klien, hasil["tiket"], template)
    assert resp.status_code == 200
    assert resp.json()["skor"] == 5
    assert resp.json()["kode"] == []


def test_periksa_fixture_seed_publik_ditolak_altered():
    # Jawaban untuk seed publik TIDAK cocok dengan data dari tiket bergaram.
    klien = _klien()
    hasil = _minta_tiket(klien, "rekap_penjualan", benih="benih-lain")
    data = (FIXTURES / "uji-rekap_penjualan-benar.xlsx").read_bytes()
    resp = _periksa(klien, hasil["tiket"], data)
    assert resp.status_code == 200
    body = resp.json()
    assert body["skor"] < 70
    assert "altered" in body["kode"]


def test_periksa_tiket_palsu_403_dan_kedaluwarsa_410():
    klien = _klien()
    hasil = _minta_tiket(klien, "rekap_penjualan")
    data = (FIXTURES / "uji-rekap_penjualan-benar.xlsx").read_bytes()
    palsu = hasil["tiket"][:-1] + ("A" if hasil["tiket"][-1] != "A" else "B")
    assert _periksa(klien, palsu, data).status_code == 403
    kemarin = datetime(2026, 11, 25, 3, 0, 0, tzinfo=timezone.utc)
    lama = terbitkan_tiket("rekap_penjualan", GARAM_TES, sekarang=kemarin)
    assert _periksa(klien, lama, data).status_code == 410


def test_periksa_bukan_xlsx_415_dan_file_besar_413():
    klien = _klien()
    hasil = _minta_tiket(klien, "absensi")
    resp = _periksa(klien, hasil["tiket"], b"halo ini teks", "jawaban.xlsx")
    assert resp.status_code == 415
    assert resp.json()["detail"]["kode"] == "bukan_arsip_valid"
    besar = (FIXTURES / "uji-absensi-benar.xlsx").read_bytes() + b"\0" * (2 * 1024 * 1024 + 1)
    resp = _periksa(klien, hasil["tiket"], besar, "jawaban.xlsx")
    assert resp.status_code == 413
    assert resp.json()["detail"]["kode"] == "file_terlalu_besar"


def test_cors_hanya_pages():
    klien = _klien()
    resp = klien.get("/sehat", headers={"Origin": "https://wibibpramana-ctrl.github.io"})
    assert resp.headers.get("access-control-allow-origin") == "https://wibibpramana-ctrl.github.io"
    resp = klien.get("/sehat", headers={"Origin": "https://evil.example"})
    assert "access-control-allow-origin" not in resp.headers


def test_pembatas_laju_429():
    klien = _klien(batas_laju=3)
    for _ in range(3):
        assert klien.post("/tugas/tiket", json={"jenis": "absensi"}).status_code == 200
    resp = klien.post("/tugas/tiket", json={"jenis": "absensi"})
    assert resp.status_code == 429
    assert resp.json()["kode"] == "terlalu_sering"


def test_log_tanpa_isi_file_dan_tiket(caplog):
    klien = _klien()
    hasil = _minta_tiket(klien, "rekap_penjualan")
    with caplog.at_level(logging.INFO, logger="office_quest"):
        resp = _periksa(klien, hasil["tiket"], b"RAHASIA-ISI-FILE-987", "jawaban.xlsx")
        assert resp.status_code == 415
        data = (FIXTURES / "uji-rekap_penjualan-benar.xlsx").read_bytes()
        resp = _periksa(klien, hasil["tiket"], data)
        assert resp.status_code == 200
    assert "RAHASIA-ISI-FILE-987" not in caplog.text
    assert hasil["tiket"] not in caplog.text


def test_garam_belum_diatur_503(monkeypatch):
    monkeypatch.delenv("OFFICE_QUEST_GARAM", raising=False)
    klien = TestClient(buat_app(garam=None))
    resp = klien.post("/tugas/tiket", json={"jenis": "absensi"})
    assert resp.status_code == 503
    assert resp.json()["detail"]["kode"] == "garam_belum_diatur"


# --- 8.8: endpoint Tantangan + /periksa dengan tiket Tantangan ---


def _minta_tiket_tantangan(klien, tiket_tugas):
    resp = klien.post("/tugas/tantangan", json={"tiket": tiket_tugas})
    assert resp.status_code == 200, resp.text
    return resp.json()


def test_tugas_tantangan_200_dan_batas_dari_tier():
    klien = _klien()
    hasil = _minta_tiket(klien, "rekap_penjualan", tier=1)
    tantangan = _minta_tiket_tantangan(klien, hasil["tiket"])
    assert tantangan["batas_menit"] == 30
    assert tantangan["jenis"] == "rekap_penjualan"
    assert tantangan["tenggat"].endswith("Z")
    hasil3 = _minta_tiket(klien, "rekap_penjualan", tier=3)
    assert _minta_tiket_tantangan(klien, hasil3["tiket"])["batas_menit"] == 10


def test_tugas_tantangan_tiket_palsu_403():
    klien = _klien()
    hasil = _minta_tiket(klien, "rekap_penjualan")
    palsu = hasil["tiket"][:-1] + ("A" if hasil["tiket"][-1] != "A" else "B")
    assert klien.post("/tugas/tantangan", json={"tiket": palsu}).status_code == 403


def test_periksa_dengan_tantangan_dalam_batas():
    klien = _klien()
    hasil = _minta_tiket(klien, "rekap_penjualan", benih="benih-88-api")
    muatan = periksa_tiket(hasil["tiket"], GARAM_TES)
    data = _bangun_jawaban_manual("rekap_penjualan", data_untuk_tiket(muatan, GARAM_TES))
    tantangan = _minta_tiket_tantangan(klien, hasil["tiket"])
    resp = klien.post(
        "/periksa",
        data={"tiket": hasil["tiket"], "tiket_tantangan": tantangan["tiket_tantangan"]},
        files={"file": ("jawaban.xlsx", data)},
    )
    assert resp.status_code == 200, resp.text
    body = resp.json()
    assert body["skor"] == 70
    assert body["tantangan"] == {"dalam_batas": True, "pengali": 1.5}


def test_periksa_tantangan_palsu_403():
    klien = _klien()
    hasil = _minta_tiket(klien, "rekap_penjualan", benih="benih-88-palsu")
    muatan = periksa_tiket(hasil["tiket"], GARAM_TES)
    data = _bangun_jawaban_manual("rekap_penjualan", data_untuk_tiket(muatan, GARAM_TES))
    tantangan = _minta_tiket_tantangan(klien, hasil["tiket"])
    palsu = tantangan["tiket_tantangan"][:-1] + (
        "A" if tantangan["tiket_tantangan"][-1] != "A" else "B"
    )
    resp = klien.post(
        "/periksa",
        data={"tiket": hasil["tiket"], "tiket_tantangan": palsu},
        files={"file": ("jawaban.xlsx", data)},
    )
    assert resp.status_code == 403
    assert resp.json()["detail"]["kode"] == "tiket_tantangan_tidak_sah"


def test_periksa_tanpa_tantangan_tanpa_kunci():
    klien = _klien()
    hasil = _minta_tiket(klien, "rekap_penjualan", benih="benih-88-tanpa")
    muatan = periksa_tiket(hasil["tiket"], GARAM_TES)
    data = _bangun_jawaban_manual("rekap_penjualan", data_untuk_tiket(muatan, GARAM_TES))
    body = _periksa(klien, hasil["tiket"], data).json()
    assert "tantangan" not in body


# --- 8.9: Tantangan tanpa hint (modifier ke-2) ---


def test_tugas_tantangan_tanpa_hint():
    klien = _klien()
    hasil = _minta_tiket(klien, "rekap_penjualan", benih="benih-89-api")
    resp = klien.post("/tugas/tantangan", json={"tiket": hasil["tiket"], "jenis": "tanpa_hint"})
    assert resp.status_code == 200, resp.text
    body = resp.json()
    assert body["modifier"] == "tanpa_hint"
    assert body["pengali"] == 1.4
    assert body["batas_menit"] is None
    # Tenggat tanpa_hint mengikuti kedaluwarsa tiket tugas.
    assert body["tenggat"] == hasil["kedaluwarsa"]


def test_tugas_tantangan_jenis_tidak_dikenal_400():
    klien = _klien()
    hasil = _minta_tiket(klien, "rekap_penjualan", benih="benih-89-buruk")
    resp = klien.post("/tugas/tantangan", json={"tiket": hasil["tiket"], "jenis": "tidak_ada"})
    assert resp.status_code == 400
    assert resp.json()["detail"]["kode"] == "jenis_tantangan_tidak_sah"


def test_periksa_dengan_tantangan_tanpa_hint():
    klien = _klien()
    hasil = _minta_tiket(klien, "rekap_penjualan", benih="benih-89-periksa")
    muatan = periksa_tiket(hasil["tiket"], GARAM_TES)
    data = _bangun_jawaban_manual("rekap_penjualan", data_untuk_tiket(muatan, GARAM_TES))
    tantangan = klien.post(
        "/tugas/tantangan", json={"tiket": hasil["tiket"], "jenis": "tanpa_hint"}
    ).json()
    resp = klien.post(
        "/periksa",
        data={"tiket": hasil["tiket"], "tiket_tantangan": tantangan["tiket_tantangan"]},
        files={"file": ("jawaban.xlsx", data)},
    )
    assert resp.status_code == 200, resp.text
    body = resp.json()
    assert body["skor"] == 70
    assert body["tantangan"] == {"dalam_batas": True, "pengali": 1.4}


def test_tugas_tantangan_tiket_harian_jenis_dihitung_ulang_server():
    """8.9b (regresi 500): tiket dari /tugas/harian -> endpoint menghitung
    ulang jenis dari benih harian, BUKAN memakai jenis yang diminta klien."""
    klien = _klien()
    harian = klien.post(
        "/tugas/harian", json={"id_pemain": "pemain-api-89", "jabatan": "Magang", "tier": 1}
    )
    assert harian.status_code == 200, harian.text
    tawaran = harian.json()["tantangan"]
    slot = tawaran["slot"]
    tiket = [t for t in harian.json()["tugas"] if t["slot"] == slot][0]["tiket"]
    lawan = "batas_waktu" if tawaran["jenis"] == "tanpa_hint" else "tanpa_hint"
    resp = klien.post("/tugas/tantangan", json={"tiket": tiket, "jenis": lawan})
    assert resp.status_code == 200, resp.text
    body = resp.json()
    assert body["modifier"] == tawaran["jenis"]
    assert body["pengali"] == tawaran["pengali"]
    assert body["batas_menit"] == tawaran["batas_menit"]


# --- 8.10: Tantangan data besar (data satu tier lebih tinggi, x1,3) ---


def _tiket_tantangan_data_besar(klien, tiket_tugas):
    resp = klien.post("/tugas/tantangan", json={"tiket": tiket_tugas, "jenis": "data_besar"})
    assert resp.status_code == 200, resp.text
    assert resp.json()["modifier"] == "data_besar"
    assert resp.json()["pengali"] == 1.3
    assert resp.json()["batas_menit"] is None
    return resp.json()["tiket_tantangan"]


def test_tugas_tantangan_tiket_harian_data_besar():
    """8.10: tiket harian pemain-api-89 -> tawaran hari itu data_besar;
    endpoint mengembalikan jenis tawaran walau diminta jenis lain."""
    klien = _klien()
    harian = klien.post(
        "/tugas/harian", json={"id_pemain": "pemain-api-89", "jabatan": "Magang", "tier": 1}
    )
    assert harian.status_code == 200, harian.text
    tawaran = harian.json()["tantangan"]
    assert tawaran["jenis"] == "data_besar"
    slot = tawaran["slot"]
    tiket = [t for t in harian.json()["tugas"] if t["slot"] == slot][0]["tiket"]
    resp = klien.post("/tugas/tantangan", json={"tiket": tiket, "jenis": "batas_waktu"})
    assert resp.status_code == 200, resp.text
    body = resp.json()
    assert body["modifier"] == "data_besar"
    assert body["pengali"] == 1.3
    assert body["batas_menit"] is None


def test_template_data_besar_tier_lebih_tinggi():
    """8.10: template + tiket Tantangan data_besar -> data tier+1;
    tanpa tiket -> tier tugas; tiket palsu -> 403."""
    klien = _klien()
    hasil = _minta_tiket(klien, "rekap_penjualan", tier=1, benih="benih-810-template")
    muatan = periksa_tiket(hasil["tiket"], GARAM_TES)
    seed = turunkan_seed(muatan["benih"], GARAM_TES)
    tantangan = _tiket_tantangan_data_besar(klien, hasil["tiket"])
    biasa = klien.get("/tugas/template", params={"tiket": hasil["tiket"]})
    assert biasa.status_code == 200, biasa.text
    assert biasa.content == template_ke_bytes("rekap_penjualan", seed, 1)
    besar = klien.get("/tugas/template", params={"tiket": hasil["tiket"], "tantangan": tantangan})
    assert besar.status_code == 200, besar.text
    assert besar.content == template_ke_bytes("rekap_penjualan", seed, 2)
    assert besar.content != biasa.content
    palsu = tantangan[:-1] + ("A" if tantangan[-1] != "A" else "B")
    assert klien.get("/tugas/template", params={"tiket": hasil["tiket"], "tantangan": palsu}).status_code == 403


def _bangun_jawaban_manual_t2_rekap(aoa):
    """Jawaban rekap tier 2 berisi nilai saja: 15 produk (D2:D16),
    Total Setelah Diskon (F2:F16 = D*(1-E/100)), total di D17/F17,
    rata-rata di D18/F18. Rumus tidak ada -> cek rumus gagal."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Data"
    for r, baris in enumerate(aoa, start=1):
        for c, nilai in enumerate(baris, start=1):
            if nilai is not None:
                ws.cell(row=r, column=c, value=nilai)
    total_d = []
    total_f = []
    for r in range(2, 17):
        nilai_d = aoa[r - 1][1] * aoa[r - 1][2]
        nilai_f = nilai_d * (1 - aoa[r - 1][4] / 100)
        ws.cell(row=r, column=4, value=nilai_d)
        ws.cell(row=r, column=6, value=nilai_f)
        total_d.append(nilai_d)
        total_f.append(nilai_f)
    ws.cell(row=17, column=4, value=sum(total_d))
    ws.cell(row=17, column=6, value=sum(total_f))
    ws.cell(row=18, column=4, value=sum(total_d) / len(total_d))
    ws.cell(row=18, column=6, value=sum(total_f) / len(total_f))
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def test_periksa_data_besar_dinilai_tier_lebih_tinggi():
    """8.10: jawaban benar tier+1 + tiket data_besar -> skor 60
    (nilai saja, tanpa rumus — nilai penuh tier 2); jawaban yang
    sama TANPA tiket (dinilai tier 1) hanya 35 — bukti tier-nya
    pindah (10 produk pertama sama di semua tier, jadi D2:D11
    tetap benar, tapi total D12/D13 tier 1 tidak terisi)."""
    klien = _klien()
    hasil = _minta_tiket(klien, "rekap_penjualan", tier=1, benih="benih-810-periksa")
    muatan = periksa_tiket(hasil["tiket"], GARAM_TES)
    muatan_t2 = dict(muatan, tier=2)
    data = _bangun_jawaban_manual_t2_rekap(data_untuk_tiket(muatan_t2, GARAM_TES))
    tantangan = _tiket_tantangan_data_besar(klien, hasil["tiket"])
    resp = klien.post(
        "/periksa",
        data={"tiket": hasil["tiket"], "tiket_tantangan": tantangan},
        files={"file": ("jawaban.xlsx", data)},
    )
    assert resp.status_code == 200, resp.text
    body = resp.json()
    assert body["skor"] == 60
    assert body["tantangan"] == {"dalam_batas": True, "pengali": 1.3}
    tanpa = klien.post(
        "/periksa",
        data={"tiket": hasil["tiket"]},
        files={"file": ("jawaban.xlsx", data)},
    )
    assert tanpa.status_code == 200, tanpa.text
    assert tanpa.json()["skor"] == 35
