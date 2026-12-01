"""Tiket tugas bertanda tangan (3.6).

Setiap tugas diwakili satu tiket: jenis, tier, benih publik, modifier,
waktu terbit, waktu kedaluwarsa, dan tanda tangan HMAC dengan garam
rahasia server. Data tugas dibuat dari benih yang dicampur garam,
sehingga membaca kode di repositori publik tidak cukup untuk
menghitung jawaban.

- Garam hanya ada di variabel lingkungan ``OFFICE_QUEST_GARAM``
  (dashboard hosting). Repo hanya memuat contoh nama variabel
  (``backend/.env.example``) tanpa nilai.
- Tiket berlaku sampai 02.00 WIB hari berikutnya, supaya pemain yang
  bermain larut tidak terpotong.
- Mode paritas berakhir di langkah ini: seed produksi selalu
  diturunkan dari garam.

Kode galat (dipakai endpoint di 3.7): tiket tidak sah -> 403,
tiket kedaluwarsa -> 410.
"""

import base64
import binascii
import hashlib
import hmac
import json
import os
import secrets
from datetime import date, datetime, time, timedelta, timezone
from zoneinfo import ZoneInfo

from app.generator import buat_data_tugas
from app.registri import jenis_dikenal

NAMA_VAR_GARAM = "OFFICE_QUEST_GARAM"
WIB = ZoneInfo("Asia/Jakarta")
JAM_KEDALUWARSA = time(2, 0)  # 02.00 WIB hari berikutnya


class GalatGaram(Exception):
    """Garam rahasia belum diatur."""


class GalatTiket(Exception):
    """Tiket tidak bisa dipakai; ``kode`` untuk mesin (dan HTTP 3.7)."""

    def __init__(self, kode, pesan):
        super().__init__(pesan)
        self.kode = kode
        self.pesan = pesan


def buat_garam():
    """Buat garam acak baru (64 karakter hex). Simpan di dashboard
    hosting, jangan di repo."""
    return secrets.token_hex(32)


def garam_dari_lingkungan():
    """Baca garam dari variabel lingkungan. Gagal keras bila belum
    diatur — jangan pernah diam-diam memakai garam bawaan/publik."""
    garam = os.environ.get(NAMA_VAR_GARAM)
    if not garam:
        raise GalatGaram(
            f"Variabel lingkungan {NAMA_VAR_GARAM} belum diatur. "
            "Isi di dashboard hosting backend (bukan di repo)."
        )
    return garam


def _kanonis(obj):
    """JSON kanonis: kunci terurut, tanpa spasi (seperti aoa_ke_json)."""
    return json.dumps(obj, ensure_ascii=False, sort_keys=True, separators=(",", ":"))


def _tanda(muatan, garam):
    return hmac.new(
        garam.encode("utf-8"),
        _kanonis(muatan).encode("utf-8"),
        hashlib.sha256,
    ).hexdigest()


def _ke_teks_iso(dt):
    return dt.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def _dari_teks_iso(teks):
    return datetime.strptime(teks, "%Y-%m-%dT%H:%M:%SZ").replace(tzinfo=timezone.utc)


def kedaluwarsa_berikutnya(sekarang):
    """02.00 WIB pada tanggal WIB besok (dari waktu terbit)."""
    tanggal_wib = sekarang.astimezone(WIB).date() + timedelta(days=1)
    return datetime.combine(tanggal_wib, JAM_KEDALUWARSA, tzinfo=WIB)


def urai_benih_harian(benih):
    """Urai benih publik 'harian-YYYY-MM-DD-<id>-<jenis>' menjadi (id_pemain, tanggal). Gagal -> ValueError (benih bukan benih harian)."""
    if not isinstance(benih, str) or not benih.startswith("harian-"):
        raise ValueError("Benih bukan benih harian.")
    tanggal = date.fromisoformat(benih[7:17])
    sisa = benih[18:]
    pisah = sisa.rfind("-")
    if pisah <= 0:
        raise ValueError("Benih harian tidak lengkap.")
    return sisa[:pisah], tanggal


def benih_harian(id_pemain, tanggal):
    """Benih publik tugas harian: pemain yang sama di hari yang sama
    selalu mendapat benih yang sama, di hari berbeda benih berbeda.
    ``tanggal`` berupa 'YYYY-MM-DD' (tanggal WIB)."""
    return f"harian-{tanggal}-{id_pemain}"


def turunkan_seed(benih_publik, garam):
    """Turunkan seed produksi dari benih publik + garam rahasia.
    Garam berbeda -> seed berbeda -> data tugas berbeda."""
    return hmac.new(
        garam.encode("utf-8"),
        str(benih_publik).encode("utf-8"),
        hashlib.sha256,
    ).hexdigest()


def terbitkan_tiket(jenis, garam, tier=1, benih_publik=None, modifier=None, sekarang=None):
    """Terbitkan tiket tugas. ``benih_publik`` bila kosong dibuat dari
    jenis + waktu terbit (unik per tiket)."""
    if not jenis_dikenal(jenis):
        raise GalatTiket("tiket_tidak_sah", f"Jenis tugas tidak dikenal: {jenis}.")
    if not isinstance(tier, int) or isinstance(tier, bool) or tier < 1:
        raise GalatTiket("tiket_tidak_sah", "Tier harus bilangan bulat >= 1.")
    if modifier is not None and not isinstance(modifier, str):
        raise GalatTiket("tiket_tidak_sah", "Modifier harus teks.")
    sekarang = sekarang or datetime.now(timezone.utc)
    muatan = {
        "jenis": jenis,
        "tier": tier,
        "benih": benih_publik or f"{jenis}-{_ke_teks_iso(sekarang)}",
        "modifier": modifier,
        "diterbitkan": _ke_teks_iso(sekarang),
        "kedaluwarsa": _ke_teks_iso(kedaluwarsa_berikutnya(sekarang)),
    }
    amplop = {"muatan": muatan, "tanda": _tanda(muatan, garam)}
    return base64.urlsafe_b64encode(_kanonis(amplop).encode("utf-8")).decode("ascii").rstrip("=")


def periksa_tiket(teks_tiket, garam, sekarang=None):
    """Periksa tiket; kembalikan muatannya. Gagal -> GalatTiket:
    'tiket_rusak' (bukan tiket), 'tiket_tidak_sah' (tanda tidak cocok,
    HTTP 403), 'tiket_kedaluwarsa' (HTTP 410)."""
    sekarang = sekarang or datetime.now(timezone.utc)
    try:
        mentah = base64.urlsafe_b64decode(teks_tiket + "=" * (-len(teks_tiket) % 4))
        amplop = json.loads(mentah.decode("utf-8"))
        muatan = amplop["muatan"]
        tanda = amplop["tanda"]
        if not isinstance(muatan, dict) or not isinstance(tanda, str):
            raise ValueError("amplop tidak lengkap")
        for kunci in ("jenis", "tier", "benih", "modifier", "diterbitkan", "kedaluwarsa"):
            if kunci not in muatan:
                raise ValueError(f"muatan tanpa {kunci}")
    except (ValueError, KeyError, TypeError, binascii.Error, UnicodeDecodeError):
        raise GalatTiket("tiket_rusak", "Tiket tidak bisa dibaca.") from None
    if not jenis_dikenal(muatan["jenis"]):
        raise GalatTiket("tiket_tidak_sah", "Jenis tugas pada tiket tidak dikenal.")
    if not hmac.compare_digest(_tanda(muatan, garam), tanda):
        raise GalatTiket("tiket_tidak_sah", "Tanda tangan tiket tidak cocok.")
    if _dari_teks_iso(muatan["kedaluwarsa"]) <= sekarang:
        raise GalatTiket("tiket_kedaluwarsa", "Tiket sudah kedaluwarsa.")
    return muatan


def data_untuk_tiket(muatan, garam):
    """Data tugas (AOA) untuk satu tiket yang sudah diperiksa:
    seed produksi = benih publik tiket + garam; tier dari tiket."""
    return buat_data_tugas(
        muatan["jenis"], turunkan_seed(muatan["benih"], garam), muatan.get("tier", 1)
    )


# --- Tiket Tantangan (8.8 batas waktu + 8.9 tanpa hint + 8.10 data besar) ---
#
# Tantangan adalah syarat tambahan pada satu tugas harian (D8):
# pemain menerima tawaran hari itu, server menerbitkan tiket
# Tantangan yang menyalin jenis/tier/benih tiket tugasnya, dengan
# modifier jenis tawarannya. batas_waktu: tenggat = waktu terbit +
# batas menit (dihitung server dari waktu terbit tiket, bukan jam
# perangkat, supaya tidak bisa dicurangi dengan memundurkan jam
# HP). tanpa_hint: tanpa batas menit, tenggat = kedaluwarsa tiket
# tugas (02.00 WIB besok) — syarat tanpa-hint-nya ditegakkan di
# frontend (tombol hint/trik nonaktif); server memastikan tiket
# sah + cocok dengan tugasnya dan memberi pengali jenisnya.
#
# Catatan jujur: pemain yang mengutak-atik simpanan lokal bisa
# melewati penegakan frontend — sama seperti semua state lokal
# game; tidak merugikan pemain lain (tanpa papan peringkat).


def terbitkan_tiket_tantangan(tiket_tugas, garam, jenis, batas_menit=None, sekarang=None):
    """Terbitkan tiket Tantangan untuk satu tiket tugas yang sah.

    ``jenis`` salah satu JENIS_TANTANGAN. batas_waktu: ``batas_menit``
    bilangan bulat >= 1 (diambil dari tier tugas oleh pemanggil).
    tanpa_hint, data_besar, dan perbaiki_file_rusak: ``batas_menit``
    diabaikan, tenggat mengikuti kedaluwarsa tiket tugas. Gagal ->
    GalatTiket (tiket tugas rusak/tidak sah/kedaluwarsa, jenis
    tidak dikenal, atau batas tidak sah).
    """
    muatan_tugas = periksa_tiket(tiket_tugas, garam, sekarang=sekarang)
    if jenis not in ("batas_waktu", "tanpa_hint", "data_besar", "perbaiki_file_rusak"):
        raise GalatTiket("tiket_tidak_sah", "Jenis Tantangan tidak dikenal.")
    sekarang = sekarang or datetime.now(timezone.utc)
    if jenis == "batas_waktu":
        if not isinstance(batas_menit, int) or isinstance(batas_menit, bool) or batas_menit < 1:
            raise GalatTiket("tiket_tidak_sah", "Batas waktu harus bilangan bulat >= 1.")
        tenggat = sekarang + timedelta(minutes=batas_menit)
    else:
        tenggat = _dari_teks_iso(muatan_tugas["kedaluwarsa"])
    muatan = {
        "jenis": muatan_tugas["jenis"],
        "tier": muatan_tugas["tier"],
        "benih": muatan_tugas["benih"],
        "modifier": jenis,
        "diterbitkan": _ke_teks_iso(sekarang),
        "kedaluwarsa": muatan_tugas["kedaluwarsa"],
        "tenggat": _ke_teks_iso(tenggat),
    }
    amplop = {"muatan": muatan, "tanda": _tanda(muatan, garam)}
    return base64.urlsafe_b64encode(_kanonis(amplop).encode("utf-8")).decode("ascii").rstrip("=")


def periksa_tiket_tantangan(teks_tiket, garam, muatan_tugas, sekarang=None):
    """Periksa tiket Tantangan terhadap muatan tiket tugasnya.

    Mengembalikan (muatan_tantangan, dalam_batas). Gagal ->
    GalatTiket 'tiket_tantangan_tidak_sah' (tanda tidak cocok,
    modifier bukan jenis Tantangan, tanpa tenggat, kedaluwarsa, atau
    jenis/tier/benih tidak sama dengan tiket tugas). batas_waktu:
    lewat tenggat BUKAN galat — dalam_batas False, penilaian tetap
    jalan normal (hadiah normal, tanpa pengali). tanpa_hint,
    data_besar, dan perbaiki_file_rusak: dalam_batas selalu True
    bila tiket sah (syarat tanpa-hint ditegakkan di frontend;
    data_besar dinilai pada tier+1 di /periksa; file rusak
    dibersihkan pemain — cek yang ada menghukum cacat yang
    tertinggal, server hanya memastikan tiket sah + pengali).
    """
    sekarang = sekarang or datetime.now(timezone.utc)
    try:
        muatan = periksa_tiket(teks_tiket, garam, sekarang=sekarang)
    except GalatTiket as e:
        raise GalatTiket("tiket_tantangan_tidak_sah", e.pesan) from None
    if muatan.get("modifier") not in ("batas_waktu", "tanpa_hint", "data_besar", "perbaiki_file_rusak"):
        raise GalatTiket(
            "tiket_tantangan_tidak_sah", "Tiket ini bukan tiket Tantangan."
        )
    if not isinstance(muatan.get("tenggat"), str):
        raise GalatTiket("tiket_tantangan_tidak_sah", "Tiket Tantangan tanpa tenggat.")
    for kunci in ("jenis", "tier", "benih"):
        if muatan.get(kunci) != muatan_tugas.get(kunci):
            raise GalatTiket(
                "tiket_tantangan_tidak_sah", "Tiket Tantangan tidak cocok dengan tugasnya."
            )
    if muatan.get("modifier") in ("tanpa_hint", "data_besar"):
        return muatan, True
    try:
        tenggat = _dari_teks_iso(muatan["tenggat"])
    except ValueError:
        raise GalatTiket(
            "tiket_tantangan_tidak_sah", "Tenggat tiket Tantangan tidak bisa dibaca."
        ) from None
    return muatan, sekarang <= tenggat


# --- Tiket Tantangan Katalog (jalur pengerjaan, langkah 2) ---
#
# Berbeda dari tiket tugas: muatannya hanya kode tantangan +
# waktu. Diterbitkan POST /tantangan/ambil, berlaku 7 hari
# (brief §5) — dipakai GET /tantangan/template (langkah 3) dan
# POST /tantangan/periksa (langkah 5). Amplopnya sama (base64url
# {muatan, tanda HMAC}), jadi kodenya mengikuti pola periksa_tiket
# tanpa memakai kuncinya (jenis/tier/benih/modifier tidak ada di
# muatan ini).

MASA_BERLAKU_TIKET_TANTANGAN_KATALOG_HARI = 7


def terbitkan_tiket_tantangan_katalog(kode, garam, sekarang=None):
    """Terbitkan tiket tantangan katalog untuk satu kode. Gagal ->
    GalatTiket bila kode kosong/bukan teks."""
    if not isinstance(kode, str) or not kode.strip():
        raise GalatTiket("tiket_tidak_sah", "Kode tantangan tidak sah.")
    sekarang = sekarang or datetime.now(timezone.utc)
    muatan = {
        "kode": kode.strip(),
        "diterbitkan": _ke_teks_iso(sekarang),
        "kedaluwarsa": _ke_teks_iso(
            sekarang + timedelta(days=MASA_BERLAKU_TIKET_TANTANGAN_KATALOG_HARI)
        ),
    }
    amplop = {"muatan": muatan, "tanda": _tanda(muatan, garam)}
    return base64.urlsafe_b64encode(_kanonis(amplop).encode("utf-8")).decode("ascii").rstrip("=")


def periksa_tiket_tantangan_katalog(teks_tiket, garam, sekarang=None):
    """Periksa tiket tantangan katalog; kembalikan muatannya.
    Gagal -> GalatTiket: 'tiket_rusak' (bukan tiket),
    'tiket_tidak_sah' (tanda tidak cocok), 'tiket_kedaluwarsa'
    (HTTP 410)."""
    sekarang = sekarang or datetime.now(timezone.utc)
    try:
        mentah = base64.urlsafe_b64decode(teks_tiket + "=" * (-len(teks_tiket) % 4))
        amplop = json.loads(mentah.decode("utf-8"))
        muatan = amplop["muatan"]
        tanda = amplop["tanda"]
        if not isinstance(muatan, dict) or not isinstance(tanda, str):
            raise ValueError("amplop tidak lengkap")
        for kunci in ("kode", "diterbitkan", "kedaluwarsa"):
            if kunci not in muatan:
                raise ValueError(f"muatan tanpa {kunci}")
    except (ValueError, KeyError, TypeError, binascii.Error, UnicodeDecodeError):
        raise GalatTiket("tiket_rusak", "Tiket tidak bisa dibaca.") from None
    if not hmac.compare_digest(_tanda(muatan, garam), tanda):
        raise GalatTiket("tiket_tidak_sah", "Tanda tangan tiket tidak cocok.")
    if _dari_teks_iso(muatan["kedaluwarsa"]) <= sekarang:
        raise GalatTiket("tiket_kedaluwarsa", "Tiket sudah kedaluwarsa.")
    return muatan
