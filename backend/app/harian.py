"""Pemilih tiga tugas harian Office Quest (7.2, Bagian 5.2).

Tiga slot per hari — pemanasan (satu tier di bawah), inti (sesuai tier),
tantang (satu tier di atas, mentok tier 3) — dengan jenis yang dipilih
acak tapi deterministik dari garam server + id pemain + tanggal, sehingga
pemain yang sama di hari yang sama selalu mendapat tiga tugas yang sama
tanpa perlu menyimpan apa pun di database.

Aturan (Bagian 5.2):
- Jenis yang sama tidak muncul dua hari berturut-turut.
- Tiap jenis yang terbuka muncul minimal sekali dalam tujuh hari.
- Bila kolam jenis terlalu kecil untuk menegakkan aturan (mis. baru 3
  jenis untuk 3 slot), aturan dilonggarkan: hari itu memakai semua jenis
  yang ada — aturan penuh berlaku sesudah kolam membesar (7.5–7.9).
  Aturan penuh butuh kolam minimal 6 jenis (3 hari ini + 3 kemarin).

Pilihan dihitung maju dari tanggal jangkar tetap, supaya pilihan satu
tanggal tidak bergantung pada tanggal berapa kita bertanya — memanggil
untuk tanggal mana pun selalu memberi hasil yang sama.

Tanggal selalu tanggal WIB dari jam server, bukan dari perangkat.
"""

import hashlib
import hmac
from datetime import date, datetime, timedelta, timezone

from app.generator import buat_rng_dari_seed
from app.registri import ambil_jenis, daftar_jenis
from app.tiket import WIB, benih_harian, terbitkan_tiket

URUTAN_JABATAN = ("Magang", "Staff", "Senior", "Supervisor", "Manager", "Direktur")
TIER_MAKS = 3
SLOT = ("pemanasan", "inti", "tantang")
TANGGAL_AWAL = date(2026, 11, 1)  # jangkar deterministik pilihan harian

# Tier awal dari hasil wawancara (7.3, diputuskan Wibi 29 Nov 2026):
# pemula 1, menengah 1, mahir 2, dilewati/belum wawancara 1.
TIER_AWAL_WAWANCARA = {"pemula": 1, "menengah": 1, "mahir": 2}

# Tier dari jabatan (7.3): Magang 1, Staff 2, Senior ke atas 3.
TIER_JABATAN = {"Magang": 1, "Staff": 2, "Senior": 3, "Supervisor": 3, "Manager": 3, "Direktur": 3}

# 8.8 (D8 diputuskan Wibi 30 Nov 2026): Tantangan = syarat tambahan
# pada satu tugas harian (bukan tugas baru). Satu tawaran per hari,
# slot dipilih seed harian; jenis Tantangan juga dipilih seed harian
# (undian ke-2 sesudah slot, jadi slot tidak berubah dari 8.8).
# batas_waktu: batas menurut tier tugas itu (rencana §12: 10–30
# menit — makin tinggi tier makin ketat, supaya tantangan tetap
# menantang bagi pemain berpengalaman); tanpa_hint: hint dan trik
# nonaktif (rencana §12). Biaya terima 20 energi (rencana §12);
# lulus dengan syarat terpenuhi -> hadiah dikali pengali jenisnya
# (batas_waktu 1,5; tanpa_hint 1,4 — rencana §12).
# 8.10: data_besar (data + penilaian satu tier lebih tinggi, x1,3;
# tugas tier 3 tidak pernah ditawari — tidak ada tier di atasnya).
# 8.11: perbaiki_file_rusak (rencana §12, x1,6 — template berisi
# cacat yang harus dibersihkan: angka bertipe teks, baris ganda,
# spasi liar, sel error; HANYA untuk jenis yang cocok — tabel data
# dengan kolom angka; absensi/penilaian/rapikan_teks/jatuh_tempo
# dikecualikan).
JENIS_TANTANGAN = ("batas_waktu", "tanpa_hint", "data_besar", "perbaiki_file_rusak")
BIAYA_TANTANGAN_HARIAN = 20
PENGALI_TANTANGAN = {"batas_waktu": 1.5, "tanpa_hint": 1.4, "data_besar": 1.3, "perbaiki_file_rusak": 1.6}
BATAS_WAKTU_MENIT = {1: 30, 2: 20, 3: 10}
JENIS_COCOK_PERBAIKI_FILE_RUSAK = (
    "rekap_penjualan",
    "stok_gudang",
    "anggaran_acara",
    "bonus_sales",
    "hitung_lembur",
    "harga_jual",
    "cari_harga",
    "laporan_wilayah",
)


def tier_awal(tingkat_wawancara):
    """Tier awal pemain dari hasil wawancara (None/asing -> 1)."""
    if tingkat_wawancara is None:
        return 1
    return TIER_AWAL_WAWANCARA.get(tingkat_wawancara, 1)


def tier_dari_jabatan(jabatan):
    """Tier dari jabatan pemain (jabatan asing -> GalatHarian)."""
    return TIER_JABATAN[URUTAN_JABATAN[_tingkat(jabatan)]]


def tier_pemain(tingkat_wawancara, jabatan):
    """Tier efektif pemain: yang lebih besar dari tier awal wawancara
    dan tier jabatan."""
    return max(tier_awal(tingkat_wawancara), tier_dari_jabatan(jabatan))


class GalatHarian(Exception):
    """Pilihan harian tidak bisa dibuat; ``kode`` untuk mesin (dan HTTP)."""

    def __init__(self, kode, pesan):
        super().__init__(pesan)
        self.kode = kode
        self.pesan = pesan


def _tingkat(jabatan):
    try:
        return URUTAN_JABATAN.index(jabatan)
    except ValueError:
        raise GalatHarian("jabatan_tidak_dikenal", f"Jabatan tidak dikenal: {jabatan}.") from None


def _kolam(jabatan):
    """Jenis tugas yang terbuka untuk jabatan (jabatan_minimal <= jabatan)."""
    tingkat = _tingkat(jabatan)
    kolam = []
    for tugas_id in daftar_jenis():
        minimal = ambil_jenis(tugas_id)["jabatan_minimal"]
        if _tingkat(minimal) <= tingkat:
            kolam.append(tugas_id)
    return kolam


def _tier_slot(tier):
    """Tier tiap slot untuk tier pemain (1..3; di atas 3 dijepit ke 3)."""
    if not isinstance(tier, int) or isinstance(tier, bool) or tier < 1:
        raise GalatHarian("tier_tidak_sah", "Tier harus bilangan bulat >= 1.")
    tier = min(tier, TIER_MAKS)
    return {
        "pemanasan": max(1, tier - 1),
        "inti": tier,
        "tantang": min(TIER_MAKS, tier + 1),
    }


def _acak_hari(garam, id_pemain, hari):
    """RNG deterministik satu hari: HMAC garam atas 'pilih-<tanggal>-<id>'."""
    tanda = hmac.new(
        garam.encode("utf-8"),
        f"pilih-{hari.isoformat()}-{id_pemain}".encode("utf-8"),
        hashlib.sha256,
    ).hexdigest()
    return buat_rng_dari_seed(tanda)


def _rng_tantangan(garam, id_pemain, tanggal):
    """RNG tawaran Tantangan hari itu (seed 'tantangan-<tanggal>-<id>' terpisah dari seed pilih tugas, supaya tawaran stabil apa pun urutan pemanggilan). Undian ke-1 = slot, ke-2 = jenis."""
    if isinstance(tanggal, str):
        tanggal = date.fromisoformat(tanggal)
    tanda = hmac.new(
        garam.encode("utf-8"),
        f"tantangan-{tanggal.isoformat()}-{id_pemain}".encode("utf-8"),
        hashlib.sha256,
    ).hexdigest()
    return buat_rng_dari_seed(tanda)


def _jenis_tantangan_mungkin(tier, jenis_tugas=None):
    """Jenis yang bisa ditawarkan untuk satu tugas: data_besar butuh
    tier di atasnya (datanya satu tier lebih tinggi), jadi tugas
    tier 3 hanya punya jenis lain; perbaiki_file_rusak hanya untuk
    jenis yang cocok (tabel data — lihat JENIS_COCOK_...; jenis
    tidak dikenal / None -> tidak ditawari, supaya aman)."""
    mungkin = list(JENIS_TANTANGAN)
    if tier >= 3:
        mungkin.remove("data_besar")
    if jenis_tugas not in JENIS_COCOK_PERBAIKI_FILE_RUSAK:
        mungkin.remove("perbaiki_file_rusak")
    return tuple(mungkin)


def tawaran_tantangan(garam, id_pemain, tanggal, tier_slot, jenis_slot=None):
    """Tawaran Tantangan hari itu: {slot, jenis, batas_menit, biaya_energi, pengali}.

    Deterministik dari garam + id + tanggal. Slot acak 0..2
    (undian ke-1, sama seperti 8.8); jenis acak dari jenis yang
    mungkin untuk tier DAN jenis tugas slot itu (undian ke-2);
    batas waktu menurut tier slot itu bila jenisnya batas_waktu,
    null bila tanpa_hint, data_besar, atau perbaiki_file_rusak.
    jenis_slot None -> perbaiki_file_rusak tidak ditawari (aman;
    pemanggil lama tanpa jenis tetap memberi hasil 8.10).
    """
    rng = _rng_tantangan(garam, id_pemain, tanggal)
    slot = SLOT[int(rng() * len(SLOT))]
    jenis_tugas = jenis_slot.get(slot) if jenis_slot else None
    mungkin = _jenis_tantangan_mungkin(tier_slot[slot], jenis_tugas)
    jenis = mungkin[int(rng() * len(mungkin))]
    return {
        "slot": slot,
        "jenis": jenis,
        "batas_menit": BATAS_WAKTU_MENIT[tier_slot[slot]] if jenis == "batas_waktu" else None,
        "biaya_energi": BIAYA_TANTANGAN_HARIAN,
        "pengali": PENGALI_TANTANGAN[jenis],
    }


def jenis_tantangan_hari_ini(garam, id_pemain, tanggal, tier, jenis_tugas=None):
    """Jenis Tantangan hari itu saja (mengulang urutan undian yang sama seperti tawaran_tantangan: slot dulu, lalu jenis — jenis
    yang mungkin mengikuti tier DAN jenis tugas yang ditantang)."""
    rng = _rng_tantangan(garam, id_pemain, tanggal)
    _slot = SLOT[int(rng() * len(SLOT))]
    mungkin = _jenis_tantangan_mungkin(tier, jenis_tugas)
    return mungkin[int(rng() * len(mungkin))]


def _pilih_satu_hari(kolam, riwayat, rng):
    """Pilih 3 jenis berbeda untuk satu hari.

    ``riwayat``: himpunan jenis 6 hari sebelumnya (terurut, kemarin
    terakhir). Jenis yang tidak muncul 6 hari wajib masuk hari ini
    (supaya tiap jenis muncul minimal sekali dalam tujuh hari); sisanya
    diisi dari jenis di luar kemarin, didahulukan yang paling lama tak
    muncul, dengan urutan acak untuk seri.
    """
    kemarin = riwayat[-1] if riwayat else set()
    terlihat = set().union(*riwayat) if riwayat else set()
    wajib = [t for t in kolam if t not in terlihat]
    calon = [t for t in kolam if t not in kemarin]
    if len(calon) < 3:
        calon = list(kolam)
    acak = list(calon)
    for i in range(len(acak) - 1, 0, -1):
        j = int(rng() * (i + 1))
        acak[i], acak[j] = acak[j], acak[i]

    def terakhir_muncul(t):
        for mundur, himpunan in enumerate(reversed(riwayat), start=1):
            if t in himpunan:
                return mundur
        return 99  # belum pernah muncul dalam jendela

    acak.sort(key=terakhir_muncul, reverse=True)  # stabil: seri tetap urutan acak
    pilihan = [t for t in acak if t in wajib]
    for t in acak:
        if len(pilihan) >= 3:
            break
        if t not in pilihan:
            pilihan.append(t)
    return pilihan[:3]


def pilih_tugas_harian(id_pemain, jabatan, tier, garam, tanggal=None, sekarang=None):
    """Tiga tugas hari ini: {tanggal, tugas: [{slot, jenis, tier, benih}]}.

    Deterministik: garam + id pemain + tanggal yang sama selalu memberi
    hasil yang sama. ``tanggal`` boleh tanggal (date) atau teks
    'YYYY-MM-DD'; kosong berarti hari ini (WIB, jam server).
    """
    if not id_pemain or not isinstance(id_pemain, str):
        raise GalatHarian("id_pemain_tidak_sah", "ID pemain harus teks tak kosong.")
    if tanggal is None:
        sekarang = sekarang or datetime.now(timezone.utc)
        tanggal = sekarang.astimezone(WIB).date()
    elif isinstance(tanggal, str):
        tanggal = date.fromisoformat(tanggal)
    if tanggal < TANGGAL_AWAL:
        raise GalatHarian(
            "tanggal_terlalu_lama", f"Tanggal sebelum {TANGGAL_AWAL.isoformat()} tidak didukung."
        )
    kolam = _kolam(jabatan)
    if len(kolam) < 3:
        raise GalatHarian(
            "kolam_terlalu_kecil", f"Hanya ada {len(kolam)} jenis terbuka, butuh minimal 3."
        )
    tier_slot = _tier_slot(tier)
    riwayat = []
    pilihan = None
    hari = TANGGAL_AWAL
    while hari <= tanggal:
        rng = _acak_hari(garam, id_pemain, hari)
        pilihan = _pilih_satu_hari(kolam, riwayat, rng)
        riwayat.append(set(pilihan))
        if len(riwayat) > 6:
            riwayat.pop(0)
        hari += timedelta(days=1)
    tugas = []
    for slot, jenis in zip(SLOT, pilihan):
        tugas.append(
            {
                "slot": slot,
                "jenis": jenis,
                "tier": tier_slot[slot],
                "benih": f"{benih_harian(id_pemain, tanggal.isoformat())}-{jenis}",
            }
        )
    return {
        "tanggal": tanggal.isoformat(),
        "tugas": tugas,
        # 8.11: undian jenis sadar jenis tugas slotnya — jenis
        # tugas per slot diteruskan supaya perbaiki_file_rusak
        # hanya ditawarkan untuk jenis yang cocok.
        "tantangan": tawaran_tantangan(
            garam, id_pemain, tanggal, tier_slot, {t["slot"]: t["jenis"] for t in tugas}
        ),
    }


def terbitkan_harian(id_pemain, jabatan, tier, garam, sekarang=None):
    """Tiga tugas hari ini beserta tiketnya: {tanggal, tugas: [{slot, jenis, tier, tiket}]}."""
    sekarang = sekarang or datetime.now(timezone.utc)
    tanggal = sekarang.astimezone(WIB).date()
    pilihan = pilih_tugas_harian(id_pemain, jabatan, tier, garam, tanggal=tanggal)
    tugas = []
    for entri in pilihan["tugas"]:
        tiket = terbitkan_tiket(
            entri["jenis"], garam, tier=entri["tier"], benih_publik=entri["benih"], sekarang=sekarang
        )
        tugas.append(
            {"slot": entri["slot"], "jenis": entri["jenis"], "tier": entri["tier"], "tiket": tiket}
        )
    return {"tanggal": pilihan["tanggal"], "tugas": tugas, "tantangan": pilihan["tantangan"]}
