"""Tes aturan ekonomi (7.14): hadiah tugas harian per jabatan.

Sumber kanonis: backend/rules/ekonomi.json (model ekonomi diputuskan
Wibi 26 Nov 2026). Frontend menyalin tabelnya ke HADIAH_PER_TUGAS di
index.html — kecocokan keduanya diperiksa scripts/uji-frontend.js.
"""

import json
import math
from pathlib import Path

from app.generator import buat_data_tugas  # noqa: F401  (pastikan paket app bisa diimpor)

DIR_RULES = Path(__file__).resolve().parent.parent / "rules"

HADIAH_HARAPAN = {
    "Magang": 150,
    "Staff": 300,
    "Senior": 500,
    "Supervisor": 1000,
    "Manager": 2000,
    "Direktur": 5000,
}
AMBANG_LEVEL_HARAPAN = [0, 1000, 7000, 27000, 87000, 287000]


def _muat_ekonomi():
    return json.loads((DIR_RULES / "ekonomi.json").read_text(encoding="utf-8"))


def test_ekonomi_struktur():
    eko = _muat_ekonomi()
    assert eko["versi"] == 1
    assert eko["ambang_lulus"] == 70
    assert eko["ambang_bonus_xp"] == 90
    assert eko["bonus_xp"] == 1.5
    assert eko["jabatan"] == ["Magang", "Staff", "Senior", "Supervisor", "Manager", "Direktur"]
    assert eko["ambang_level"] == AMBANG_LEVEL_HARAPAN
    assert eko["hadiah_per_tugas"] == HADIAH_HARAPAN


def test_ekonomi_bonus_xp_bulat():
    """Skor >= 90: XP = hadiah x 1,5 — semua hasil harus bulat."""
    eko = _muat_ekonomi()
    for jabatan, dasar in eko["hadiah_per_tugas"].items():
        bonus = dasar * eko["bonus_xp"]
        assert math.isclose(bonus, round(bonus)), jabatan
        assert bonus > dasar
    assert {j: round(v * 1.5) for j, v in HADIAH_HARAPAN.items()} == {
        "Magang": 225,
        "Staff": 450,
        "Senior": 750,
        "Supervisor": 1500,
        "Manager": 3000,
        "Direktur": 7500,
    }
