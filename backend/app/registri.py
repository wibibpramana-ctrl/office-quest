"""Registri jenis tugas Office Quest (7.1).

Satu sumber kebenaran untuk semua jenis tugas: ``backend/rules/registri.json``.
Tiap entri: id, nama, jabatan_minimal, skill, generator (nama fungsi di
``app.generator``), aturan (file JSON di ``backend/rules/``),
nama_file_template, brief (daftar varian; varian pertama = brief yang
sudah dipakai di game).

Generator, pemeriksa, pembuat template, dan tiket membaca registri ini,
bukan daftar jenis yang ditulis manual di tiap modul — supaya menambah
jenis tugas baru (Fase 7.5 ke atas) cukup menambah satu entri.
"""

import json
from pathlib import Path

_DIR_RULES = Path(__file__).resolve().parent.parent / "rules"
_NAMA_FILE = _DIR_RULES / "registri.json"

_KUNCI_WAJIB = (
    "id",
    "nama",
    "jabatan_minimal",
    "skill",
    "generator",
    "aturan",
    "nama_file_template",
    "brief",
    "tier",
)

_registri = None


def _validasi(data):
    """Periksa bentuk registri; gagal keras bila ada yang janggal."""
    if not isinstance(data, dict) or not isinstance(data.get("jenis"), list):
        raise ValueError("Registri harus berisi daftar 'jenis'.")
    ids = set()
    for entri in data["jenis"]:
        if not isinstance(entri, dict):
            raise ValueError("Tiap entri registri harus berupa objek.")
        hilang = [k for k in _KUNCI_WAJIB if k not in entri]
        if hilang:
            raise ValueError(f"Entri registri tanpa {hilang}: {entri.get('id')!r}.")
        if entri["id"] in ids:
            raise ValueError(f"Id jenis tugas ganda di registri: {entri['id']!r}.")
        ids.add(entri["id"])
        if not isinstance(entri["skill"], list) or not entri["skill"]:
            raise ValueError(f"Jenis {entri['id']!r} tanpa skill.")
        if not isinstance(entri["brief"], list) or not entri["brief"]:
            raise ValueError(f"Jenis {entri['id']!r} tanpa varian brief.")
        if not (_DIR_RULES / entri["aturan"]).is_file():
            raise ValueError(
                f"File aturan jenis {entri['id']!r} tidak ada: {entri['aturan']}."
            )
        tier = entri["tier"]
        if (
            not isinstance(tier, list)
            or not tier
            or any(not isinstance(t, int) or isinstance(t, bool) for t in tier)
        ):
            raise ValueError(f"Jenis {entri['id']!r} tanpa daftar tier yang sah.")
        for t in tier:
            if t == 1:
                continue
            nama = entri["aturan"]
            nama_tier = nama[:-5] + f"_t{t}.json" if nama.endswith(".json") else nama + f"_t{t}"
            if not (_DIR_RULES / nama_tier).is_file():
                raise ValueError(
                    f"File aturan tier {t} jenis {entri['id']!r} tidak ada: {nama_tier}."
                )
        if "brief_tier" in entri and not isinstance(entri["brief_tier"], dict):
            raise ValueError(f"Jenis {entri['id']!r} brief_tier bukan objek.")
    return {entri["id"]: entri for entri in data["jenis"]}


def muat_registri():
    """Seluruh registri sebagai dict id -> entri (dimuat sekali)."""
    global _registri
    if _registri is None:
        with open(_NAMA_FILE, encoding="utf-8") as f:
            _registri = _validasi(json.load(f))
    return _registri


def daftar_jenis():
    """Daftar id jenis tugas, sesuai urutan di registri."""
    return list(muat_registri())


def ambil_jenis(tugas_id):
    """Satu entri registri. Id tak dikenal -> ValueError."""
    try:
        return muat_registri()[tugas_id]
    except KeyError:
        raise ValueError(f"Jenis tugas tidak dikenal: {tugas_id}") from None


def jenis_dikenal(tugas_id):
    """Benar bila id ada di registri."""
    return tugas_id in muat_registri()


def segarkan_registri():
    """Muat ulang registri dari file (untuk tes)."""
    global _registri
    _registri = None
