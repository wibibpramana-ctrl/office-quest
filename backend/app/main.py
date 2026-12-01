"""API backend Office Quest (FastAPI).

Endpoint:
- GET  /sehat            — cek hidup
- POST /tugas/tiket      — terbitkan tiket satu jenis tugas
- POST /tugas/harian     — tiga tugas hari ini (Fase 7.2)
- GET  /tugas/template   — unduh template .xlsx (pakai tiket)
- POST /periksa          — periksa file jawaban (tiket + file)
- POST /tantangan/ambil  — ambil tantangan katalog (jalur pengerjaan, langkah 2)
- GET  /tantangan/diambil — daftar tantangan yang sedang diambil (langkah 2)
- POST /akun/daftar      — daftar akun baru (Fase 5.2)
- POST /akun/masuk       — masuk, terbitkan token sesi (Fase 5.2)
- POST /akun/keluar      — keluar, hapus sesi (Fase 5.2)
- GET  /akun/saya        — info akun sendiri (Fase 5.2)
- POST /akun/ganti-kata-sandi — ganti kata sandi (Fase 5.2)
- POST /akun/migrasi      — pindahkan progres lokal ke akun (Fase 5.4)
- GET  /akun/progres      — baca progres tersimpan (Fase 5.5)
- POST /akun/progres      — simpan progres (Fase 5.5)
- GET  /akun/wawancara    — baca hasil wawancara (Fase 5.6)
- POST /akun/wawancara    — simpan hasil wawancara (Fase 5.6)

Aturan keamanan (3.5–3.7):
- CORS hanya untuk alamat GitHub Pages game.
- Pembatas laju per IP (jendela geser 60 detik) untuk endpoint tugas,
  periksa, dan akun.
- Log hanya mencatat metode/jalan/status/waktu/ukuran/skor/kode —
  TIDAK PERNAH isi file, string tiket, token sesi, atau garam.
- Garam dibaca dari variabel lingkungan OFFICE_QUEST_GARAM (malas:
  dibaca saat pertama dipakai; bila belum diatur endpoint tugas
  menjawab 503). Akun/sesi (Fase 5.2): kata sandi hanya hash argon2id,
  token sesi disimpan sebagai hash SHA-256; basis data SQLite dari
  OFFICE_QUEST_DB (bila belum diatur endpoint akun menjawab 503).
  Endpoint tugas/periksa belum memakai otentikasi (mode tamu diizinkan
  Tahap 2).

Kode galat: 400 permintaan tidak valid, 401 belum masuk / sesi habis /
kredensial salah, 403 tiket tidak sah, 409 nama/email sudah dipakai,
410 tiket kedaluwarsa, 413 file terlalu besar, 415 bukan .xlsx,
429 terlalu sering, 503 server belum dikonfigurasi / waktu habis.
"""

import json
import logging
import time
from contextlib import contextmanager
from datetime import datetime, timedelta, timezone
from pathlib import Path

from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse, Response
from pydantic import BaseModel

from app import akun as layanan_akun
from app.akun import GalatAkun
from app.checker import (
    data_tantangan_diubah,
    muat_aturan,
    muat_aturan_tantangan,
    periksa_bytes,
    periksa_tantangan_bytes,
)
from app.db import buka_db
from app.harian import (
    BATAS_WAKTU_MENIT,
    JENIS_TANTANGAN,
    PENGALI_TANTANGAN,
    GalatHarian,
    jenis_tantangan_hari_ini,
    terbitkan_harian,
)
from app.template import nama_file_template, template_ke_bytes, template_ke_bytes_rusak
from app.tiket import (
    WIB,
    GalatGaram,
    GalatTiket,
    benih_harian,
    data_untuk_tiket,
    garam_dari_lingkungan,
    periksa_tiket,
    periksa_tiket_tantangan,
    periksa_tiket_tantangan_katalog,
    terbitkan_tiket,
    terbitkan_tiket_tantangan,
    terbitkan_tiket_tantangan_katalog,
    turunkan_seed,
    urai_benih_harian,
)
from app.validasi import BATAS_WAKTU_DETIK, BatasWaktu, GalatValidasi, validasi_unggahan

ASAL_PAGES = "https://wibibpramana-ctrl.github.io"
BATAS_LAJU_PER_MENIT = 30
TIPE_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

logger = logging.getLogger("office_quest")
logger.setLevel(logging.INFO)  # tanpa ini, baris info tidak muncul di log server
if not logger.handlers:
    # Handler sendiri supaya log muncul di stderr server (uvicorn tidak
    # memasang handler untuk logger aplikasi).
    _handler = logging.StreamHandler()
    _handler.setFormatter(logging.Formatter("%(levelname)s: %(message)s"))
    logger.addHandler(_handler)

_DIR_CONTENT = Path(__file__).resolve().parent.parent.parent / "content"


def catat(peristiwa, **rincian):
    """Satu baris log key=value. Jangan pernah memasukkan isi file,
    string tiket, atau garam ke rincian."""
    logger.info(peristiwa + " " + " ".join(f"{k}={v}" for k, v in rincian.items()))


class PembatasLaju:
    """Pembatas laju per IP, jendela geser 60 detik, di memori."""

    def __init__(self, batas_per_menit=BATAS_LAJU_PER_MENIT):
        self.batas = batas_per_menit
        self.riwayat = {}

    def izinkan(self, ip):
        sekarang = time.monotonic()
        daftar = [t for t in self.riwayat.get(ip, []) if sekarang - t < 60]
        if len(daftar) >= self.batas:
            self.riwayat[ip] = daftar
            return False
        daftar.append(sekarang)
        self.riwayat[ip] = daftar
        return True

    def reset(self):
        self.riwayat.clear()


def _ip_klien(request):
    teruskan = request.headers.get("x-forwarded-for", "")
    if teruskan:
        return teruskan.split(",")[0].strip()
    return request.client.host if request.client else "tidak-diketahui"


def _galat_tiket_http(e):
    if e.kode == "tiket_kedaluwarsa":
        return HTTPException(410, detail={"kode": e.kode, "pesan": e.pesan})
    return HTTPException(403, detail={"kode": e.kode, "pesan": e.pesan})


_KODE_HTTP_VALIDASI = {
    "file_terlalu_besar": 413,
    "dekompresi_terlalu_besar": 413,
    "sel_terlalu_banyak": 413,
    "xlsm_ditolak": 415,
    "ekstensi_salah": 415,
    "bukan_arsip_valid": 415,
    "bukan_xlsx": 415,
    "waktu_habis": 503,
}


def _muat_deadline(jenis):
    """Deadline dari content/tugas/<jenis>.json; None bila tidak ada."""
    try:
        with open(_DIR_CONTENT / "tugas" / f"{jenis}.json", encoding="utf-8") as f:
            return json.load(f).get("deadline")
    except Exception:
        return None


def _parameter_brief(jenis, aoa):
    """Parameter untuk mengisi placeholder brief ({{jumlah}}, {{deadline}}):
    jumlah = banyak baris data (di antara header dan baris Total/Rata-rata)."""
    jumlah = 0
    for baris in aoa[1:]:
        pertama = baris[0] if baris else None
        if isinstance(pertama, str) and (pertama.startswith("Total") or pertama.startswith("Rata-rata")):
            break
        jumlah += 1
    return {"jumlah": jumlah, "deadline": _muat_deadline(jenis)}


def _dapatkan_garam(request):
    garam = request.app.state.garam
    if garam is None:
        try:
            garam = garam_dari_lingkungan()
        except GalatGaram as e:
            raise HTTPException(503, detail={"kode": "garam_belum_diatur", "pesan": str(e)}) from None
        request.app.state.garam = garam
    return garam


class TiketMinta(BaseModel):
    jenis: str
    tier: int = 1
    id_pemain: str | None = None
    benih: str | None = None
    modifier: str | None = None


class HarianMinta(BaseModel):
    id_pemain: str
    jabatan: str
    tier: int = 1


class TantanganMinta(BaseModel):
    tiket: str
    # Jenis yang diminta (dari tawaran harian di frontend). Bila
    # benih tiket tugas adalah benih harian, server menghitung
    # ulang jenis hari itu dan yang dipakai adalah hasil hitungan
    # server — klien tidak memilih jenisnya. Bila benih bukan
    # benih harian (mis. tiket /tugas/tiket langsung), dipakai
    # yang diminta; kosong -> batas_waktu (kompatibel 8.8).
    jenis: str = "batas_waktu"


def buat_app(garam=None, batas_laju_per_menit=BATAS_LAJU_PER_MENIT):
    app = FastAPI(title="Office Quest Backend")

    app.state.garam = garam
    app.state.pembatas = PembatasLaju(batas_laju_per_menit)

    @app.middleware("http")
    async def pembatas_dan_catat(request, call_next):
        mulai = time.monotonic()
        jalan = request.url.path
        if (
            jalan.startswith("/tugas/")
            or jalan == "/periksa"
            or jalan.startswith("/tantangan/")
            or jalan.startswith("/akun/")
        ):
            if request.method in ("GET", "POST") and not request.app.state.pembatas.izinkan(_ip_klien(request)):
                catat("terlalu_sering", metode=request.method, jalan=jalan, ip=_ip_klien(request))
                return JSONResponse(
                    status_code=429,
                    content={"kode": "terlalu_sering", "pesan": "Terlalu banyak permintaan, coba lagi sebentar lagi."},
                )
        respons = await call_next(request)
        catat(
            "permintaan",
            metode=request.method,
            jalan=jalan,
            status=respons.status_code,
            ms=round((time.monotonic() - mulai) * 1000),
        )
        return respons

    # CORS paling luar (ditambahkan terakhir) supaya preflight OPTIONS
    # dijawab sebelum menyentuh pembatas laju.
    app.add_middleware(
        CORSMiddleware,
        allow_origins=[ASAL_PAGES],
        allow_methods=["GET", "POST"],
        allow_headers=["Content-Type", "Authorization"],  # Authorization: token sesi (5.2)
    )

    @app.get("/sehat")
    def sehat():
        return {"status": "ok"}

    @app.post("/tugas/tiket")
    def buat_tiket(data: TiketMinta, request: Request):
        garam = _dapatkan_garam(request)
        benih = data.benih
        if benih is None and data.id_pemain:
            benih = benih_harian(data.id_pemain, datetime.now(WIB).date().isoformat())
        try:
            tiket = terbitkan_tiket(
                data.jenis, garam, tier=data.tier, benih_publik=benih, modifier=data.modifier
            )
            muatan = periksa_tiket(tiket, garam)
        except GalatTiket as e:
            raise HTTPException(400, detail={"kode": e.kode, "pesan": e.pesan}) from None
        aoa = data_untuk_tiket(muatan, garam)
        catat("tiket", jenis=data.jenis, tier=data.tier, ip=_ip_klien(request))
        return {
            "tiket": tiket,
            "jenis": muatan["jenis"],
            "tier": muatan["tier"],
            "kedaluwarsa": muatan["kedaluwarsa"],
            "parameter_brief": _parameter_brief(muatan["jenis"], aoa),
        }

    @app.post("/tugas/harian")
    def tugas_harian(data: HarianMinta, request: Request):
        garam = _dapatkan_garam(request)
        try:
            hasil = terbitkan_harian(data.id_pemain, data.jabatan, data.tier, garam)
        except GalatHarian as e:
            raise HTTPException(400, detail={"kode": e.kode, "pesan": e.pesan}) from None
        catat("harian", jabatan=data.jabatan, tier=data.tier, ip=_ip_klien(request))
        return hasil

    @app.post("/tugas/tantangan")
    def buat_tiket_tantangan(data: TantanganMinta, request: Request):
        """Terbitkan tiket Tantangan untuk satu tiket tugas (8.8 + 8.9 + 8.11).

        Jenisnya: bila benih tiket tugas adalah benih harian,
        dihitung ulang server dari tanggal + id pemain + tier +
        jenis tugas (klien tidak memilih jenisnya; data_besar hanya
        bila tier tugas < 3, perbaiki_file_rusak hanya bila jenis
        tugasnya cocok); bila bukan benih harian, dipakai jenis
        yang diminta (kosong -> batas_waktu). batas_waktu: batas
        menit dari tier (T1 30, T2 20, T3 10), tenggat = sekarang +
        batas. tanpa_hint, data_besar, perbaiki_file_rusak: tanpa
        batas menit, tenggat = kedaluwarsa tiket tugas. Tiket tugas
        yang rusak/tidak sah/kedaluwarsa -> galat tiket seperti
        biasa; jenis tidak dikenal -> 400.
        """
        garam = _dapatkan_garam(request)
        try:
            muatan_tugas = periksa_tiket(data.tiket, garam)
        except GalatTiket as e:
            raise _galat_tiket_http(e) from None
        jenis_diminta = data.jenis or "batas_waktu"
        if jenis_diminta not in JENIS_TANTANGAN:
            raise HTTPException(
                400, detail={"kode": "jenis_tantangan_tidak_sah", "pesan": "Jenis Tantangan tidak dikenal."}
            )
        try:
            id_pemain, tanggal = urai_benih_harian(muatan_tugas.get("benih", ""))
            jenis = jenis_tantangan_hari_ini(
                garam, id_pemain, tanggal, muatan_tugas.get("tier", 1), muatan_tugas.get("jenis")
            )
        except ValueError:
            jenis = jenis_diminta
        batas_menit = BATAS_WAKTU_MENIT.get(muatan_tugas.get("tier", 1), 20) if jenis == "batas_waktu" else None
        try:
            tiket = terbitkan_tiket_tantangan(data.tiket, garam, jenis, batas_menit)
            muatan = periksa_tiket(tiket, garam)
        except GalatTiket as e:
            raise HTTPException(400, detail={"kode": e.kode, "pesan": e.pesan}) from None
        catat("tantangan", jenis=muatan_tugas["jenis"], tier=muatan_tugas["tier"], ip=_ip_klien(request))
        return {
            "tiket_tantangan": tiket,
            "jenis": muatan["jenis"],
            "tier": muatan["tier"],
            "modifier": jenis,
            "pengali": PENGALI_TANTANGAN[jenis],
            "batas_menit": batas_menit,
            "tenggat": muatan["tenggat"],
        }

    @app.get("/tugas/template")
    def unduh_template(tiket: str, request: Request, tantangan: str = None):
        garam = _dapatkan_garam(request)
        try:
            muatan = periksa_tiket(tiket, garam)
        except GalatTiket as e:
            raise _galat_tiket_http(e) from None
        # 8.10: bila tiket Tantangan data_besar yang sah dikirim,
        # template berisi data satu tier lebih tinggi (tier+1).
        # 8.11: bila tiket Tantangan perbaiki_file_rusak yang sah
        # dikirim, template berisi cacat yang harus dibersihkan
        # (tier sama). Tiket palsu/tidak cocok -> 403 seperti
        # /periksa.
        tier = muatan.get("tier", 1)
        seed = turunkan_seed(muatan["benih"], garam)
        isi = None
        if tantangan:
            try:
                muatan_tantangan, dalam_batas = periksa_tiket_tantangan(
                    tantangan, garam, muatan
                )
            except GalatTiket as e:
                raise HTTPException(403, detail={"kode": e.kode, "pesan": e.pesan}) from None
            if muatan_tantangan.get("modifier") == "data_besar" and dalam_batas:
                tier = min(tier + 1, 3)
                isi = template_ke_bytes(muatan["jenis"], seed, tier)
            elif muatan_tantangan.get("modifier") == "perbaiki_file_rusak" and dalam_batas:
                isi = template_ke_bytes_rusak(muatan["jenis"], seed, tier)
        if isi is None:
            isi = template_ke_bytes(muatan["jenis"], seed, tier)
        catat("template", jenis=muatan["jenis"], ukuran=len(isi), ip=_ip_klien(request))
        return Response(
            content=isi,
            media_type=TIPE_XLSX,
            headers={"Content-Disposition": f'attachment; filename="{nama_file_template(muatan["jenis"])}"'},
        )

    @app.post("/periksa")
    async def periksa_jawaban(
        request: Request,
        tiket: str = Form(...),
        file: UploadFile = File(...),
        tiket_tantangan: str = Form(None),
    ):
        garam = _dapatkan_garam(request)
        try:
            muatan = periksa_tiket(tiket, garam)
        except GalatTiket as e:
            raise _galat_tiket_http(e) from None
        # 8.8 + 8.9: tiket Tantangan (opsional) diperiksa duluan —
        # palsu atau tidak cocok dengan tugas -> 403; lewat tenggat
        # (batas_waktu) bukan galat, penilaian tetap jalan dengan
        # hadiah normal. Pengali mengikuti modifier tiketnya.
        tantangan = None
        modifier_tantangan = None
        if tiket_tantangan:
            try:
                _muatan_tantangan, dalam_batas = periksa_tiket_tantangan(
                    tiket_tantangan, garam, muatan
                )
            except GalatTiket as e:
                raise HTTPException(403, detail={"kode": e.kode, "pesan": e.pesan}) from None
            modifier_tantangan = _muatan_tantangan["modifier"]
            tantangan = {
                "dalam_batas": dalam_batas,
                "pengali": PENGALI_TANTANGAN[modifier_tantangan] if dalam_batas else 1.0,
            }
        # 8.10: data_besar dinilai pada data + aturan satu tier
        # lebih tinggi (template yang diunduh juga tier+1).
        tier_efektif = muatan.get("tier", 1)
        if modifier_tantangan == "data_besar" and tantangan["dalam_batas"]:
            tier_efektif = min(tier_efektif + 1, 3)
        data = await file.read()
        batas = BatasWaktu(BATAS_WAKTU_DETIK)
        try:
            validasi_unggahan(data, file.filename, batas_waktu=batas)
            aturan = muat_aturan(muatan["jenis"], tier_efektif)
            hasil = periksa_bytes(
                data,
                turunkan_seed(muatan["benih"], garam),
                aturan,
                batas_waktu=batas,
                tier=tier_efektif,
            )
        except GalatValidasi as e:
            catat("periksa_gagal", jenis=muatan["jenis"], kode=e.kode, ukuran=len(data))
            raise HTTPException(
                status_code=_KODE_HTTP_VALIDASI.get(e.kode, 400),
                detail={"kode": e.kode, "pesan": e.pesan},
            ) from None
        catat(
            "periksa",
            jenis=muatan["jenis"],
            skor=hasil["skor"],
            lulus=hasil["lulus"],
            kode=",".join(hasil["kode"]) or "-",
            ukuran=len(data),
        )
        jawaban = {
            "skor": hasil["skor"],
            "lulus": hasil["lulus"],
            "centang": hasil["centang"],
            "kode": hasil["kode"],
            "batas_waktu": "ok",
        }
        # 8.8: kunci "tantangan" hanya bila tiket Tantangan
        # dikirim (tanggapan lama tanpa tantangan tetap sama).
        if tantangan is not None:
            jawaban["tantangan"] = tantangan
        return jawaban

    # --- Tantangan katalog (jalur pengerjaan, langkah 2) ---

    BIAYA_TANTANGAN_KATALOG = {
        "Mudah": 10,
        "Sedang": 20,
        "Sulit": 30,
        "Ekstra Sulit": 40,
    }

    # Pesan chat pemberi saat pemain lulus satu tantangan (langkah 5,
    # brief §8 langkah 5). Gaya tiap karakter mengikuti DATA_KARAKTER
    # (Bima formal, Rina hangat, Dito santai); Bu Olla/Miko/Jio/Tono
    # belum punya baris DATA_KARAKTER — kalimatnya dibuat sependek
    # mungkin mengikuti perannya.
    PESAN_LULUS_TANTANGAN = {
        "Pak Bima": "Kerja bagus. {judul} selesai dengan skor {skor}. +{koin} koin sudah masuk.",
        "Bu Olla": "Terima kasih, sudah saya catat. {judul} selesai, skor {skor}. +{koin} koin masuk.",
        "Rina": "Keren! {judul} selesai, skor {skor}. +{koin} koin buat kamu!",
        "Miko": "Mantap! {judul} beres, skor {skor}. +{koin} koin sudah masuk!",
        "Dito": "Mantap. {judul} selesai, skor {skor}. +{koin} koin. Mau kopi?",
        "Jio": "Paket selesai! {judul} skor {skor}. +{koin} koin masuk.",
        "Tono": "Sudah beres. {judul} selesai, skor {skor}. +{koin} koin masuk.",
    }

    # Pemberi tantangan (nama tampilan di katalog) -> id kontak chat.
    # Pesan server disimpan dengan id kontak (bukan nama tampilan)
    # supaya bangunChatDariDaftar memasukkannya ke percakapan yang
    # benar (state.chat memakai id: bima/rina/dito/monyet). Pemberi
    # tanpa kontak chat (Bu Olla/Jio/Tono) tetap disimpan dengan id
    # calonnya — pesannya muncul begitu Tahap 4 menambahkan kontak
    # itu.
    KONTAK_PEMBERI_TANTANGAN = {
        "Pak Bima": "bima",
        "Bu Olla": "olla",
        "Rina": "rina",
        "Miko": "monyet",
        "Dito": "dito",
        "Jio": "jio",
        "Tono": "tono",
    }

    def _pesan_lulus_tantangan(pemberi, judul, skor, koin, item_eksklusif):
        pola = PESAN_LULUS_TANTANGAN.get(
            pemberi, "Kerja bagus. {judul} selesai dengan skor {skor}. +{koin} koin sudah masuk."
        )
        isi = pola.format(judul=judul, skor=skor, koin=koin)
        if item_eksklusif:
            nama_item = " ".join(str(item_eksklusif).split()[1:]) or str(item_eksklusif)
            if pemberi == "Jio":
                isi += f" {nama_item} sudah kuantar ke mejamu."
            else:
                isi += f" Jio akan mengantarkan {nama_item} ke mejamu."
        return isi
    ENERGI_MAKS = 100
    ENERGI_PULIH_DETIK = 300  # +1 tiap 5 menit (sama seperti frontend 8.7)

    def _iso_waktu(dt):
        return dt.isoformat()

    def _muat_katalog_tantangan():
        """Katalog tantangan dari content/tantangan/katalog.json
        (peta kode -> entri). Dibaca per permintaan supaya dorongan
        katalog baru langsung berlaku tanpa restart; None bila
        file tidak ada/rusak."""
        try:
            with open(_DIR_CONTENT / "tantangan" / "katalog.json", encoding="utf-8") as f:
                data = json.load(f)
            return {e["kode"]: e for e in data}
        except Exception:
            return None

    def _pulihkan_energi(energi, cap_iso, sekarang):
        """Pulihkan energi dari cap waktu (aturan sama seperti
        pulihkanEnergi frontend 8.7: +1 tiap 5 menit, cap hanya
        maju sebesar interval yang terpakai, penuh -> cap =
        sekarang, cap rusak/masa depan -> cap = sekarang, 0
        pulih). Mengembalikan (energi, cap_iso_baru)."""
        if energi >= ENERGI_MAKS:
            return ENERGI_MAKS, _iso_waktu(sekarang)
        try:
            cap = datetime.fromisoformat((cap_iso or "").replace("Z", "+00:00"))
            if cap.tzinfo is None:
                cap = cap.replace(tzinfo=timezone.utc)
        except ValueError:
            return energi, _iso_waktu(sekarang)
        if cap > sekarang:
            return energi, _iso_waktu(sekarang)
        lewat = int((sekarang - cap).total_seconds() // ENERGI_PULIH_DETIK)
        if lewat <= 0:
            return energi, cap_iso
        tambah = min(ENERGI_MAKS - energi, lewat)
        cap_baru = cap + timedelta(seconds=tambah * ENERGI_PULIH_DETIK)
        return energi + tambah, _iso_waktu(cap_baru)

    class AmbilTantanganMinta(BaseModel):
        kode: str

    @app.post("/tantangan/ambil")
    def ambil_tantangan_katalog(data: AmbilTantanganMinta, request: Request):
        """Ambil satu tantangan katalog (langkah 2).

        Harus masuk (tamu -> 401). Kode tidak dikenal -> 400.
        Sudah selesai -> 409. Ambil pertama: energi server
        dipulihkan dulu dari cap waktu, lalu dipotong biaya
        tingkat (10/20/30/40); energi kurang -> 403
        energi_kurang (dengan biaya + energi saat itu).
        Ambil ulang tantangan yang sudah diambil: gratis,
        hanya menerbitkan tiket baru. Tiket berlaku 7 hari
        (brief §5). Energi server yang dikembalikan adalah
        nilai sesudah pemulihan + pemotongan — frontend
        mengikuti nilai ini (bukan hitungan lokalnya).
        """
        garam = _dapatkan_garam(request)
        katalog = _muat_katalog_tantangan()
        if katalog is None:
            raise HTTPException(
                503,
                detail={"kode": "katalog_tidak_tersedia", "pesan": "Katalog tantangan tidak bisa dimuat."},
            )
        kode = (data.kode or "").strip()
        entri = katalog.get(kode)
        if entri is None:
            raise HTTPException(
                400,
                detail={"kode": "tantangan_tidak_dikenal", "pesan": "Kode tantangan tidak dikenal."},
            )
        biaya = BIAYA_TANTANGAN_KATALOG[entri["tingkat"]]
        sekarang = datetime.now(timezone.utc)
        with _db() as conn:
            akun = _akun_saat_ini(request, conn)
            selesai = conn.execute(
                "SELECT 1 FROM tantangan_selesai WHERE akun_id = ? AND tantangan_id = ?",
                (akun["id"], kode),
            ).fetchone()
            if selesai:
                raise HTTPException(
                    409,
                    detail={"kode": "tantangan_sudah_selesai", "pesan": "Tantangan ini sudah selesai."},
                )
            diambil = conn.execute(
                "SELECT 1 FROM tantangan_diambil WHERE akun_id = ? AND tantangan_id = ?",
                (akun["id"], kode),
            ).fetchone()
            baris = conn.execute(
                "SELECT energi, energi_dihitung_pada FROM progres WHERE akun_id = ?",
                (akun["id"],),
            ).fetchone()
            if baris is None:
                energi, cap = ENERGI_MAKS, _iso_waktu(sekarang)
            else:
                energi, cap = _pulihkan_energi(
                    baris["energi"], baris["energi_dihitung_pada"], sekarang
                )
            dipotong = 0
            if diambil is None:
                if energi < biaya:
                    raise HTTPException(
                        403,
                        detail={
                            "kode": "energi_kurang",
                            "pesan": f"Energi kurang — butuh {biaya}.",
                            "biaya": biaya,
                            "energi": energi,
                        },
                    )
                energi -= biaya
                dipotong = biaya
                conn.execute(
                    "INSERT INTO tantangan_diambil (akun_id, tantangan_id, diambil_pada, energi_dipotong)"
                    " VALUES (?, ?, ?, ?)",
                    (akun["id"], kode, _iso_waktu(sekarang), biaya),
                )
            if baris is None:
                conn.execute(
                    "INSERT INTO progres (akun_id, xp, koin, level, energi, energi_dihitung_pada,"
                    " streak_absen, terakhir_absen, diperbarui_pada)"
                    " VALUES (?, 0, 0, 1, ?, ?, 0, NULL, ?)",
                    (akun["id"], energi, cap, _iso_waktu(sekarang)),
                )
            else:
                conn.execute(
                    "UPDATE progres SET energi = ?, energi_dihitung_pada = ?, diperbarui_pada = ?"
                    " WHERE akun_id = ?",
                    (energi, cap, _iso_waktu(sekarang), akun["id"]),
                )
            conn.commit()
        tiket = terbitkan_tiket_tantangan_katalog(kode, garam, sekarang=sekarang)
        muatan_tiket = periksa_tiket_tantangan_katalog(tiket, garam, sekarang=sekarang)
        catat("tantangan_ambil", kode=kode, dipotong=dipotong, ip=_ip_klien(request))
        return {
            "tiket": tiket,
            "kode": kode,
            "tingkat": entri["tingkat"],
            "kedaluwarsa": muatan_tiket["kedaluwarsa"],
            "energi": energi,
            "energi_dipotong": dipotong,
        }

    @app.get("/tantangan/diambil")
    def daftar_tantangan_diambil(request: Request):
        """Daftar tantangan yang sedang diambil pemain (untuk
        mengisi state.tantanganDiambil + slot menu Tugas).
        Harus masuk (tamu -> 401). Entri katalog yang tidak
        ditemukan dilewati (katalog berubah sesudah diambil)."""
        with _db() as conn:
            akun = _akun_saat_ini(request, conn)
            baris = conn.execute(
                "SELECT tantangan_id, diambil_pada, energi_dipotong FROM tantangan_diambil"
                " WHERE akun_id = ? ORDER BY diambil_pada",
                (akun["id"],),
            ).fetchall()
        katalog = _muat_katalog_tantangan() or {}
        hasil = []
        for r in baris:
            entri = katalog.get(r["tantangan_id"])
            if entri is None:
                continue
            hasil.append(
                {
                    "kode": r["tantangan_id"],
                    "judul": entri["judul"],
                    "pemberi": entri["pemberi"],
                    "tingkat": entri["tingkat"],
                    "hadiah_koin": entri["hadiah_koin"],
                    "skor_minimum": entri["skor_minimum"],
                    "item_eksklusif": entri.get("item_eksklusif"),
                    "memerlukan_grafik": bool(entri.get("memerlukan_grafik")),
                    "diambil_pada": r["diambil_pada"],
                    "energi_dipotong": r["energi_dipotong"],
                }
            )
        return {"diambil": hasil}

    @app.get("/tantangan/template")
    def unduh_template_tantangan(tiket: str, request: Request):
        """Template .xlsx tantangan katalog (langkah 3): periksa tiket
        katalog (tidak sah -> 403, kedaluwarsa -> 410), lalu baca file
        <folder tantangan>/<slug>.xlsx dari checkout repo dan kirim
        sebagai attachment dengan nama file aslinya. Tidak ada
        pembangkitan, tidak ada pengacakan — file yang diterima
        pemain byte-identik dengan file di repo. Jalur diambil dari
        katalog (data server), bukan dari permintaan, dan tetap
        dikunci ke dalam checkout repo (tolak "..")."""
        garam = _dapatkan_garam(request)
        try:
            muatan = periksa_tiket_tantangan_katalog(tiket, garam)
        except GalatTiket as e:
            raise _galat_tiket_http(e) from None
        kode = muatan.get("kode", "")
        katalog = _muat_katalog_tantangan()
        if katalog is None:
            raise HTTPException(
                503,
                detail={"kode": "katalog_tidak_tersedia", "pesan": "Katalog tantangan tidak bisa dimuat."},
            )
        entri = katalog.get(kode)
        if entri is None:
            raise HTTPException(
                400,
                detail={"kode": "tantangan_tidak_dikenal", "pesan": "Kode tantangan tidak dikenal."},
            )
        nama_folder = (entri.get("slug") or "").strip()
        nama_file = (entri.get("xlsx") or "").strip()
        akar = _DIR_CONTENT.parent
        jalur = (akar / nama_folder / nama_file).resolve()
        if (
            not nama_folder
            or not nama_file
            or ".." in Path(nama_folder).parts
            or ".." in Path(nama_file).parts
            or not jalur.is_relative_to(akar)
            or jalur.parent != (akar / nama_folder).resolve()
        ):
            raise HTTPException(
                403,
                detail={"kode": "jalur_tidak_sah", "pesan": "Jalur template tidak sah."},
            )
        try:
            isi = jalur.read_bytes()
        except OSError:
            raise HTTPException(
                503,
                detail={"kode": "template_tidak_tersedia", "pesan": "Template tantangan tidak tersedia."},
            ) from None
        catat("tantangan_template", kode=kode, ukuran=len(isi), ip=_ip_klien(request))
        return Response(
            content=isi,
            media_type=TIPE_XLSX,
            headers={"Content-Disposition": f'attachment; filename="{nama_file}"'},
        )

    def _jalur_template_tantangan(entri):
        """Jalur file template satu entri katalog, dikunci ke checkout
        repo (tolak \"..\"). Dipakai /tantangan/periksa untuk
        anti-ubah-data; logika jalurnya sama seperti langkah 3."""
        nama_folder = (entri.get("slug") or "").strip()
        nama_file = (entri.get("xlsx") or "").strip()
        akar = _DIR_CONTENT.parent
        jalur = (akar / nama_folder / nama_file).resolve()
        if (
            not nama_folder
            or not nama_file
            or ".." in Path(nama_folder).parts
            or ".." in Path(nama_file).parts
            or not jalur.is_relative_to(akar)
            or jalur.parent != (akar / nama_folder).resolve()
        ):
            raise HTTPException(
                403,
                detail={"kode": "jalur_tidak_sah", "pesan": "Jalur template tidak sah."},
            )
        return jalur

    @app.post("/tantangan/periksa")
    async def periksa_tantangan_katalog(
        request: Request,
        tiket: str = Form(...),
        file: UploadFile = File(...),
    ):
        """Nilai jawaban tantangan katalog (langkah 5): periksa tiket
        katalog (tidak sah -> 403, kedaluwarsa -> 410), harus masuk
        (tamu -> 401), sudah selesai -> 409 (sebelum menilai),
        validasi unggahan seperti /periksa (2 MB, .xlsx), nilai
        dengan rule file tantangan. Sel sumber template yang diubah
        pemain menandai kode \"altered\" dan membatalkan lulus —
        hadiah tidak diberikan (brief §7: pemain tidak bisa lolos
        dengan mengubah angka soal). Lulus: +koin di progres (XP
        tidak disentuh), item eksklusif ke inventori
        (sumber \"tantangan:<kode>\"), baris tantangan_selesai,
        pesan chat pemberi, hapus tantangan_diambil. Gagal: tanpa
        hadiah, boleh coba lagi dengan tiket yang sama selama
        berlaku."""
        garam = _dapatkan_garam(request)
        try:
            muatan = periksa_tiket_tantangan_katalog(tiket, garam)
        except GalatTiket as e:
            raise _galat_tiket_http(e) from None
        kode = muatan.get("kode", "")
        katalog = _muat_katalog_tantangan()
        if katalog is None:
            raise HTTPException(
                503,
                detail={"kode": "katalog_tidak_tersedia", "pesan": "Katalog tantangan tidak bisa dimuat."},
            )
        entri = katalog.get(kode)
        if entri is None:
            raise HTTPException(
                400,
                detail={"kode": "tantangan_tidak_dikenal", "pesan": "Kode tantangan tidak dikenal."},
            )
        with _db() as conn:
            akun = _akun_saat_ini(request, conn)
            selesai = conn.execute(
                "SELECT 1 FROM tantangan_selesai WHERE akun_id = ? AND tantangan_id = ?",
                (akun["id"], kode),
            ).fetchone()
            if selesai:
                raise HTTPException(
                    409,
                    detail={"kode": "tantangan_sudah_selesai", "pesan": "Tantangan ini sudah selesai."},
                )
        data = await file.read()
        batas = BatasWaktu(BATAS_WAKTU_DETIK)
        try:
            validasi_unggahan(data, file.filename, batas_waktu=batas)
            aturan = muat_aturan_tantangan(kode)
        except GalatValidasi as e:
            catat("tantangan_periksa_gagal", kode=kode, kode_galat=e.kode, ukuran=len(data))
            raise HTTPException(
                status_code=_KODE_HTTP_VALIDASI.get(e.kode, 400),
                detail={"kode": e.kode, "pesan": e.pesan},
            ) from None
        except (OSError, ValueError, KeyError) as e:
            raise HTTPException(
                503,
                detail={"kode": "aturan_tidak_tersedia", "pesan": "Aturan penilaian tantangan ini tidak tersedia."},
            ) from None
        hasil = periksa_tantangan_bytes(data, aturan)
        try:
            template_bytes = _jalur_template_tantangan(entri).read_bytes()
        except OSError:
            raise HTTPException(
                503,
                detail={"kode": "template_tidak_tersedia", "pesan": "Template tantangan tidak tersedia."},
            ) from None
        kode_hasil = list(hasil["kode"])
        lulus = bool(hasil["lulus"])
        if data_tantangan_diubah(template_bytes, data, aturan):
            kode_hasil.append("altered")
            lulus = False
        hadiah_koin = 0
        item_eksklusif = None
        if lulus:
            hadiah_koin = int(entri["hadiah_koin"])
            sekarang = datetime.now(timezone.utc)
            with _db() as conn:
                akun = _akun_saat_ini(request, conn)
                selesai = conn.execute(
                    "SELECT 1 FROM tantangan_selesai WHERE akun_id = ? AND tantangan_id = ?",
                    (akun["id"], kode),
                ).fetchone()
                if selesai:
                    raise HTTPException(
                        409,
                        detail={"kode": "tantangan_sudah_selesai", "pesan": "Tantangan ini sudah selesai."},
                    )
                cur = conn.execute(
                    "UPDATE progres SET koin = koin + ?, diperbarui_pada = ? WHERE akun_id = ?",
                    (hadiah_koin, _iso_waktu(sekarang), akun["id"]),
                )
                if cur.rowcount == 0:
                    conn.execute(
                        "INSERT INTO progres (akun_id, xp, koin, level, energi, energi_dihitung_pada,"
                        " streak_absen, terakhir_absen, diperbarui_pada)"
                        " VALUES (?, 0, ?, 1, ?, ?, 0, NULL, ?)",
                        (akun["id"], hadiah_koin, ENERGI_MAKS, _iso_waktu(sekarang), _iso_waktu(sekarang)),
                    )
                item_teks = (entri.get("item_eksklusif") or "").strip()
                if item_teks:
                    item_eksklusif = item_teks
                    conn.execute(
                        "INSERT OR IGNORE INTO inventori (akun_id, item_id, diperoleh_pada, sumber)"
                        " VALUES (?, ?, ?, ?)",
                        (akun["id"], item_teks.split()[0], _iso_waktu(sekarang), f"tantangan:{kode}"),
                    )
                conn.execute(
                    "INSERT INTO tantangan_selesai (akun_id, tantangan_id, skor, selesai_pada)"
                    " VALUES (?, ?, ?, ?)",
                    (akun["id"], kode, hasil["skor"], _iso_waktu(sekarang)),
                )
                pemberi = entri["pemberi"]
                conn.execute(
                    "INSERT INTO pesan_chat (akun_id, karakter, pengirim, isi, dibuat_pada, dibaca)"
                    " VALUES (?, ?, 'karakter', ?, ?, 0)",
                    (
                        akun["id"],
                        KONTAK_PEMBERI_TANTANGAN.get(pemberi, "bima"),
                        _pesan_lulus_tantangan(
                            pemberi, entri["judul"], hasil["skor"], hadiah_koin, item_eksklusif
                        ),
                        _iso_waktu(sekarang),
                    ),
                )
                conn.execute(
                    "DELETE FROM tantangan_diambil WHERE akun_id = ? AND tantangan_id = ?",
                    (akun["id"], kode),
                )
                conn.commit()
        catat(
            "tantangan_periksa",
            kode=kode,
            skor=hasil["skor"],
            lulus=lulus,
            kode_hasil=",".join(kode_hasil) or "-",
            ukuran=len(data),
        )
        return {
            "skor": hasil["skor"],
            "lulus": lulus,
            "centang": hasil["centang"],
            "kode": kode_hasil,
            "hadiah_koin": hadiah_koin,
            "item_eksklusif": item_eksklusif,
        }

    # --- Akun & sesi (Fase 5.2) ---

    @contextmanager
    def _db():
        conn = buka_db()
        if conn is None:
            raise HTTPException(
                503,
                detail={
                    "kode": "basis_data_belum_diatur",
                    "pesan": "Basis data belum diatur di server.",
                },
            )
        try:
            yield conn
        finally:
            conn.close()

    def _galat_akun_http(e):
        return HTTPException(e.status, detail={"kode": e.kode, "pesan": e.pesan})

    def _token_dari_header(request):
        auth = request.headers.get("authorization", "")
        if auth.lower().startswith("bearer "):
            return auth[7:].strip()
        return None

    def _akun_saat_ini(request, conn):
        try:
            akun, _sesi = layanan_akun.akun_dari_token(
                conn, _token_dari_header(request)
            )
        except GalatAkun as e:
            raise _galat_akun_http(e) from None
        return akun

    class DaftarMinta(BaseModel):
        nama_akun: str
        kata_sandi: str
        nama_panggilan: str | None = None
        email: str | None = None
        perangkat: str | None = None

    class MasukMinta(BaseModel):
        nama_akun: str
        kata_sandi: str
        perangkat: str | None = None

    class GantiKataSandiMinta(BaseModel):
        kata_sandi_lama: str
        kata_sandi_baru: str

    class MigrasiMinta(BaseModel):
        xp: int
        koin: int
        chat: list[dict] = []

    class ProgresMinta(BaseModel):
        xp: int
        koin: int
        chat: list[dict] = []
        hint: dict = {}
        inventori: list[str] = []
        terpasang: dict = {}
        # 8.7: energi + cap waktunya (opsional — klien lama
        # tidak mengirimnya, energi server dibiarkan).
        energi: int | None = None
        energi_dihitung_pada: str | None = None

    class WawancaraMinta(BaseModel):
        skor: dict | None = None
        dilewati: bool = False

    @app.post("/akun/daftar", status_code=201)
    def daftar(data: DaftarMinta, request: Request):
        with _db() as conn:
            try:
                akun_id = layanan_akun.buat_akun(
                    conn, data.nama_akun, data.nama_panggilan, data.email, data.kata_sandi
                )
                token = layanan_akun.buat_sesi(conn, akun_id, data.perangkat)
            except GalatAkun as e:
                raise _galat_akun_http(e) from None
            akun = layanan_akun.cari_akun_id(conn, akun_id)
        catat("daftar", ip=_ip_klien(request))
        return {**layanan_akun.info_akun_publik(akun), "token": token}

    @app.post("/akun/masuk")
    def masuk(data: MasukMinta, request: Request):
        with _db() as conn:
            try:
                akun = layanan_akun.periksa_masuk(conn, data.nama_akun, data.kata_sandi)
                token = layanan_akun.buat_sesi(conn, akun["id"], data.perangkat)
            except GalatAkun as e:
                raise _galat_akun_http(e) from None
        catat("masuk", ip=_ip_klien(request))
        return {"token": token, "akun": layanan_akun.info_akun_publik(akun)}

    @app.post("/akun/keluar")
    def keluar(request: Request):
        with _db() as conn:
            try:
                token = _token_dari_header(request)
                layanan_akun.akun_dari_token(conn, token)
                layanan_akun.hapus_sesi(conn, token)
            except GalatAkun as e:
                raise _galat_akun_http(e) from None
        catat("keluar", ip=_ip_klien(request))
        return {"status": "ok"}

    @app.get("/akun/saya")
    def saya(request: Request):
        with _db() as conn:
            akun = _akun_saat_ini(request, conn)
        return layanan_akun.info_akun_publik(akun)

    @app.post("/akun/ganti-kata-sandi")
    def ganti_kata_sandi(data: GantiKataSandiMinta, request: Request):
        with _db() as conn:
            try:
                token = _token_dari_header(request)
                akun, _sesi = layanan_akun.akun_dari_token(conn, token)
                if not layanan_akun.periksa_kata_sandi(
                    akun["hash_kata_sandi"], data.kata_sandi_lama
                ):
                    raise GalatAkun("kredensial_salah", "Kata sandi lama salah.", 401)
                layanan_akun.validasi_kata_sandi(data.kata_sandi_baru)
                layanan_akun.ganti_kata_sandi(
                    conn, akun["id"], layanan_akun.hash_kata_sandi(data.kata_sandi_baru)
                )
                layanan_akun.hapus_sesi_lain(conn, akun["id"], token)
            except GalatAkun as e:
                raise _galat_akun_http(e) from None
        catat("ganti_kata_sandi", ip=_ip_klien(request))
        return {"status": "ok"}

    @app.post("/akun/migrasi")
    def migrasi(data: MigrasiMinta, request: Request):
        with _db() as conn:
            try:
                akun = _akun_saat_ini(request, conn)
                hasil = layanan_akun.migrasi_progres(
                    conn, akun["id"], data.xp, data.koin, data.chat
                )
            except GalatAkun as e:
                raise _galat_akun_http(e) from None
        catat(
            "migrasi",
            akun_id=akun["id"],
            xp=data.xp,
            koin=data.koin,
            pesan=hasil["pesan_chat"],
        )
        return {"status": "ok", "progres": hasil}

    @app.get("/akun/progres")
    def baca_progres(request: Request):
        with _db() as conn:
            akun = _akun_saat_ini(request, conn)
            hasil = layanan_akun.baca_progres(conn, akun["id"])
        return {"status": "ok", "progres": hasil}

    @app.post("/akun/progres")
    def simpan_progres(data: ProgresMinta, request: Request):
        with _db() as conn:
            try:
                akun = _akun_saat_ini(request, conn)
                hasil = layanan_akun.simpan_progres(
                    conn,
                    akun["id"],
                    data.xp,
                    data.koin,
                    data.chat,
                    data.hint,
                    data.inventori,
                    data.terpasang,
                    energi=data.energi,
                    energi_dihitung_pada=data.energi_dihitung_pada,
                )
            except GalatAkun as e:
                raise _galat_akun_http(e) from None
        catat("simpan_progres", ip=_ip_klien(request))
        return {"status": "ok", "progres": hasil}

    @app.get("/akun/wawancara")
    def baca_wawancara(request: Request):
        with _db() as conn:
            akun = _akun_saat_ini(request, conn)
            hasil = layanan_akun.baca_wawancara(conn, akun["id"])
        return {"status": "ok", "wawancara": hasil}

    @app.post("/akun/wawancara")
    def simpan_wawancara(data: WawancaraMinta, request: Request):
        with _db() as conn:
            try:
                akun = _akun_saat_ini(request, conn)
                hasil = layanan_akun.simpan_wawancara(
                    conn, akun["id"], data.skor, data.dilewati
                )
            except GalatAkun as e:
                raise _galat_akun_http(e) from None
        catat("simpan_wawancara", ip=_ip_klien(request))
        return {"status": "ok", "wawancara": hasil}

    return app


app = buat_app()
