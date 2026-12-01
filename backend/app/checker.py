"""Mesin pemeriksa file .xlsx Office Quest (Python).

Port dari ``periksaWorkbook`` di ``index.html``. Aturan cek dibaca dari
``backend/rules/<tugas>.json`` (bentuk evaluator, lihat
``docs/skema-aturan.md``). Nilai harapan selalu dihitung dari data seed
(generator), bukan dari file — jadi mengubah angka di file tidak bisa
mengubah target.

Sel dibaca dengan openpyxl dua kali: sekali tanpa ``data_only`` (rumus)
dan sekali dengan ``data_only`` (nilai cache), karena satu pemuatan
openpyxl tidak bisa memberi keduanya sekaligus. Kedua pembacaan memakai
mode aliran (``read_only``) dan hanya sheet yang diperiksa — sheet lain
di file tidak pernah dibaca, supaya file besar dengan sheet tambahan
tidak memperlambat pemeriksa. Model selnya meniru
sel SheetJS: ``rumus`` (= ``sel.f``, tanpa "="), ``nilai`` (= ``sel.v``,
nilai cache atau literal), ``error`` (= ``sel.t === "e"``).

Jenis cek Tahap 1 yang didukung: value, value_each, is_formula,
formula_uses, no_errors. Jenis baru yang sudah dibuat (7.5): urutan,
filter_aktif; (7.6): format_angka — lihat skema 2.1. (Sisanya —
sheet_ada, bersih — dibuat saat dibutuhkan.) Evaluator baru (7.7):
if_bertingkat; kali dan hitung_bersyarat memakai nilai rujukan dari
cek value_each lain bila kolomnya bukan data seed.
"""

import datetime
import io
import json
import math
import re
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import load_workbook

from app.generator import buat_data_tugas
from app.registri import ambil_jenis, jenis_dikenal

TOLERANSI_NILAI = 0.01
URUTAN_KODE = ["altered", "nocache", "err", "rowval", "urutan", "filter", "format", "sum", "hard"]
# Epoch sistem tanggal Excel 1900: nomor seri 1 = 1900-01-01 (7.13).
EPOCH_EXCEL = datetime.date(1899, 12, 30)

_DIR_RULES = Path(__file__).resolve().parent.parent / "rules"


# ---------------------------------------------------------------------------
# Alamat sel & range (A1)
# ---------------------------------------------------------------------------

def kolom_ke_indeks(huruf):
    """'A' -> 0, 'B' -> 1, 'AA' -> 26 (``kolomKeIndeks`` di JS)."""
    idx = 0
    for ch in str(huruf).upper():
        idx = idx * 26 + (ord(ch) - 64)
    return idx - 1


def indeks_ke_kolom(idx):
    """0 -> 'A', 26 -> 'AA' (``indeksKeKolom`` di JS)."""
    s = ""
    n = idx + 1
    while n > 0:
        sisa = (n - 1) % 26
        s = chr(65 + sisa) + s
        n = (n - 1) // 26
    return s


def parse_alamat_sel(teks):
    """'D12' -> {'kolom': 3, 'baris': 12} (baris 1-based)."""
    m = re.match(r"^\s*\$?([A-Za-z]+)\$?(\d+)\s*$", str(teks))
    if not m:
        return None
    return {"kolom": kolom_ke_indeks(m.group(1)), "baris": int(m.group(2))}


def nama_sel(kolom, baris):
    return indeks_ke_kolom(kolom) + str(baris)


def parse_range(teks):
    """'D2:D11' (atau satu sel 'D12') -> daftar alamat urut baris."""
    bagian = str(teks).split(":")
    awal = parse_alamat_sel(bagian[0])
    if not awal:
        return []
    akhir = parse_alamat_sel(bagian[1]) if len(bagian) > 1 else awal
    if not akhir:
        return []
    daftar = []
    for b in range(awal["baris"], akhir["baris"] + 1):
        for k in range(awal["kolom"], akhir["kolom"] + 1):
            daftar.append({"kolom": k, "baris": b})
    return daftar


def alamat_sasaran(cek):
    """Daftar alamat sasaran satu aturan cek (range, kalau tidak cell)."""
    if cek.get("range"):
        return parse_range(cek["range"])
    if cek.get("cell"):
        a = parse_alamat_sel(cek["cell"])
        return [a] if a else []
    return []


def teks_sasaran(cek):
    return cek.get("range") or cek.get("cell") or ""


# ---------------------------------------------------------------------------
# Model sel (meniru sel SheetJS)
# ---------------------------------------------------------------------------

@dataclass
class Sel:
    rumus: str | None = None  # tanpa "=", seperti sel.f
    nilai: object = None      # nilai cache / literal, seperti sel.v
    error: bool = False       # sel.t === "e"
    format: str | None = None  # number_format openpyxl, mis. '"Rp"#,##0' / '0.00%'


@dataclass
class Lembar:
    nama: str
    sel: dict = field(default_factory=dict)  # (kolom, baris) -> Sel
    filter_ref: str | None = None  # rentang filter otomatis, mis. "A1:C11"


def _peta_sel_aliran(data, nama_sheet):
    """Gabung dua pembacaan aliran (read_only) satu sheet menjadi peta sel
    model SheetJS: sekali tanpa ``data_only`` (rumus), sekali dengan
    ``data_only`` (nilai cache). Hanya sheet bernama itu yang dibaca —
    sheet lain tidak pernah disentuh. Kembalikan peta {(kolom, baris):
    Sel} atau None bila sheet tidak ada / file tidak bisa dibaca."""
    try:
        wb_rumus = load_workbook(io.BytesIO(data), data_only=False, read_only=True)
        wb_cache = load_workbook(io.BytesIO(data), data_only=True, read_only=True)
    except Exception:
        return None
    if nama_sheet not in wb_rumus.sheetnames:
        return None
    ws_rumus = wb_rumus[nama_sheet]
    ws_cache = wb_cache[nama_sheet] if nama_sheet in wb_cache.sheetnames else None
    # Peta nilai cache dulu (dipakai saat menggabungkan + untuk sel yang
    # hanya ada di pemuatan cache).
    cache = {}
    if ws_cache is not None:
        for baris in ws_cache.iter_rows():
            for sel in baris:
                if getattr(sel, "column", None) is None:
                    continue
                cache[(sel.column - 1, sel.row)] = sel
    peta = {}
    for baris in ws_rumus.iter_rows():
        for sel in baris:
            # Baris aliran diisi EmptyCell (tanpa kolom/baris) untuk sel
            # yang tidak ada di XML — lewati, sama seperti _cells.
            if getattr(sel, "column", None) is None:
                continue
            kolom = sel.column - 1
            baris_no = sel.row
            rumus = None
            error = False
            if sel.data_type == "f":
                rumus = str(sel.value)[1:] if str(sel.value).startswith("=") else str(sel.value)
            if sel.data_type == "e":
                error = True
            sel_cache = cache.get((kolom, baris_no))
            nilai = None
            if sel_cache is not None:
                nilai = sel_cache.value
                if sel_cache.data_type == "e":
                    error = True
            # Sel yang benar-benar kosong di kedua pemuatan tidak dicatat.
            if rumus is None and nilai is None and not error:
                continue
            peta[(kolom, baris_no)] = Sel(
                rumus=rumus, nilai=nilai, error=error,
                format=getattr(sel, "number_format", None),
            )
    # Sel yang hanya ada di pemuatan cache (nilai tanpa rumus).
    for (kolom, baris_no), sel_cache in cache.items():
        if (kolom, baris_no) in peta:
            continue
        nilai = sel_cache.value
        error = sel_cache.data_type == "e"
        if nilai is None and not error:
            continue
        peta[(kolom, baris_no)] = Sel(
            rumus=None, nilai=nilai, error=error,
            format=getattr(sel_cache, "number_format", None),
        )
    wb_rumus.close()
    wb_cache.close()
    return peta


def _baca_filter(data, nama_sheet):
    """Rentang filter otomatis satu sheet (``ws.auto_filter.ref``).

    Lembar aliran (``read_only``) tidak mengenal ``auto_filter`` — baca
    sekali lagi tanpa ``read_only``. Hanya dipanggil bila aturan memakai
    cek ``filter_aktif`` (7.5), supaya file besar tanpa cek itu tetap
    dibaca lewat aliran saja."""
    try:
        wb = load_workbook(io.BytesIO(data), data_only=False, read_only=False)
    except Exception:
        return None
    try:
        if nama_sheet not in wb.sheetnames:
            return None
        ref = wb[nama_sheet].auto_filter.ref
        return ref if ref else None
    except Exception:
        return None
    finally:
        try:
            wb.close()
        except Exception:
            pass


def muat_lembar(data, nama_sheet, butuh_filter=False):
    """Baca bytes .xlsx, kembalikan Lembar bernama itu, atau None bila
    sheet tidak ada / file tidak bisa dibaca (diperlakukan seperti
    sheet tidak ada, sama seperti wb null di periksaWorkbook)."""
    peta = _peta_sel_aliran(data, nama_sheet)
    if peta is None:
        return None
    filter_ref = _baca_filter(data, nama_sheet) if butuh_filter else None
    return Lembar(nama=nama_sheet, sel=peta, filter_ref=filter_ref)


def ambil_sel(lembar, kolom, baris):
    if lembar is None:
        return None
    return lembar.sel.get((kolom, baris))


# ---------------------------------------------------------------------------
# Helper nilai sel
# ---------------------------------------------------------------------------

def tanggal_ke_serial(tanggal):
    """Tanggal -> nomor seri Excel (hari sejak 1899-12-30)."""
    return (tanggal - EPOCH_EXCEL).days


def serial_ke_tanggal(serial):
    """Nomor seri Excel -> tanggal."""
    return EPOCH_EXCEL + datetime.timedelta(days=int(serial))


def tambah_bulan(tanggal, bulan):
    """EDATE: tambah bulan, hari dijepit ke akhir bulan bila meluap."""
    total = (tanggal.year * 12 + (tanggal.month - 1)) + bulan
    tahun, bulan_baru = divmod(total, 12)
    bulan_baru += 1
    if bulan_baru == 12:
        hari_max = 31
    else:
        hari_max = (datetime.date(tahun, bulan_baru + 1, 1) - datetime.date(tahun, bulan_baru, 1)).days
    return datetime.date(tahun, bulan_baru, min(tanggal.day, hari_max))


def hari_kerja(awal, akhir):
    """NETWORKDAYS: hitung Senin-Jumat dari awal s.d. akhir (inklusif)."""
    if akhir < awal:
        return -hari_kerja(akhir, awal)
    hitung = 0
    d = awal
    while d <= akhir:
        if d.weekday() < 5:
            hitung += 1
        d += datetime.timedelta(days=1)
    return hitung


def urai_angka_teks(teks):
    """Angka dari teks berformat tampilan (30 Nov 2026 — kasus Wibi):
    Google Sheets mengekspor hasil rumus sebagai TEKS berformat
    ("Rp2,810,000", "50.18%") yang float() biasa tidak bisa baca,
    sehingga 7 cek nilai Anggaran Acara gagal "tidak bisa dibaca".

    Aturan (lokal Indonesia dulu, sesuai format game):
    - "%" di akhir -> persen: bagi 100 sesudah diurai.
    - "Rp" di depan (boleh pakai spasi, boleh sesudah "-") dibuang;
      "-" di depan dipertahankan.
    - Bila "." dan "," sama-sama ada, yang TERAKHIR pemisah desimal,
      yang lain ribuan ("1.234,56" / "1,234.56" -> 1234.56).
    - Bila hanya satu macam pemisah dan muncul >1 kali -> semuanya
      ribuan ("2.810.000" / "2,810,000" -> 2810000).
    - Bila hanya satu pemisah sekali: 1–2 digit sesudahnya ->
      desimal ("50.18" -> 50.18); tepat 3 digit -> ribuan, KECUALI
      bagian depannya "0" ("0.282" -> 0.282; "2.810" -> 2810).
    - Selain itu None (teks bukan angka).
    """
    if not isinstance(teks, str):
        return None
    s = teks.strip()
    if not s:
        return None
    persen = False
    if s.endswith("%"):
        persen = True
        s = s[:-1].strip()
        if not s:
            return None
    negatif = False
    if s.startswith("-"):
        negatif = True
        s = s[1:].strip()
    elif s.startswith("+"):
        s = s[1:].strip()
    if s[:2].lower() == "rp":
        s = s[2:].strip()
        if s.startswith("-"):
            negatif = True
            s = s[1:].strip()
    if not s:
        return None
    if not re.fullmatch(r"[0-9][0-9.,]*", s):
        return None
    titik = s.count(".")
    koma = s.count(",")
    if titik and koma:
        if s.rfind(".") > s.rfind(","):
            s = s.replace(",", "")
        else:
            s = s.replace(".", "").replace(",", ".")
    elif titik > 1 or koma > 1:
        s = s.replace(".", "").replace(",", "")
    elif titik == 1 or koma == 1:
        pemisah = "." if titik == 1 else ","
        depan, belakang = s.split(pemisah)
        if len(belakang) == 3 and depan != "0":
            s = depan + belakang  # ribuan
        else:
            s = depan + "." + belakang  # desimal
    try:
        n = float(s)
    except ValueError:
        return None
    if not math.isfinite(n):
        return None
    if negatif:
        n = -n
    if persen:
        n = n / 100.0
    return n


def nilai_cache_angka(sel):
    """Nilai cache sel sebagai angka; None bila kosong/bukan angka/error.

    Sel tanggal dibaca openpyxl (data_only) sebagai datetime bila selnya
    berformat tanggal (7.13) — ubah jadi nomor seri Excel supaya bisa
    dibandingkan dengan harapan tanggal.

    Teks berformat tampilan ("Rp2.810.000", "50,18%") diurai lewat
    urai_angka_teks (30 Nov 2026); teks angka polos yang lolos dari
    pengurai (mis. "1e5") tetap dicoba float() biasa.
    """
    if sel is None or sel.error or sel.nilai is None or sel.nilai == "":
        return None
    if isinstance(sel.nilai, datetime.datetime):
        return float(tanggal_ke_serial(sel.nilai.date()))
    if isinstance(sel.nilai, datetime.date):
        return float(tanggal_ke_serial(sel.nilai))
    if isinstance(sel.nilai, bool):
        return 1.0 if sel.nilai else 0.0
    if isinstance(sel.nilai, (int, float)):
        n = float(sel.nilai)
        return n if math.isfinite(n) else None
    if isinstance(sel.nilai, str):
        n = urai_angka_teks(sel.nilai)
        if n is not None:
            return n
        try:
            n = float(sel.nilai)
        except ValueError:
            return None
        return n if math.isfinite(n) else None
    return None


def sel_berisi_angka(sel):
    """Sel 'berisi angka': nilai cache berupa angka (bukan error/kosong).

    Tanggal (datetime dari openpyxl) dihitung berisi angka juga — di
    baliknya nomor seri (7.13). Teks berformat tampilan yang bisa
    diurai jadi angka ("Rp2.810.000") juga dihitung berisi angka
    (30 Nov 2026) — sebelumnya lolos dari deteksi hard-code.
    """
    if sel is None or sel.error:
        return False
    if isinstance(sel.nilai, (int, float)) and not isinstance(sel.nilai, bool) and math.isfinite(sel.nilai):
        return True
    if isinstance(sel.nilai, (datetime.datetime, datetime.date)):
        return True
    if isinstance(sel.nilai, str):
        return urai_angka_teks(sel.nilai) is not None
    return False


def sel_punya_rumus(sel):
    return sel is not None and isinstance(sel.rumus, str) and sel.rumus.strip() != ""


def cache_kosong(sel):
    return sel is None or sel.nilai is None or sel.nilai == ""


def angka_sama(a, b):
    return abs(a - b) <= TOLERANSI_NILAI


def format_angka(n):
    """Seperti formatAngka di JS: bulatkan ke 2 desimal (Math.round)."""
    if not isinstance(n, (int, float)) or isinstance(n, bool) or not math.isfinite(n):
        return "—"
    bulat = math.floor(n * 100 + 0.5) / 100
    if bulat == int(bulat):
        return str(int(bulat))
    return repr(bulat)


def nama_fungsi_rumus(rumus):
    """Nama fungsi dari teks rumus (tanpa '='), huruf besar, tanpa duplikat."""
    hasil = []
    for m in re.finditer(r"([A-Za-z][A-Za-z0-9_.]*)\s*\(", str(rumus)):
        nama = m.group(1).upper()
        if nama not in hasil:
            hasil.append(nama)
    return hasil


# ---------------------------------------------------------------------------
# Nilai harapan dari data seed
# ---------------------------------------------------------------------------

def _ke_angka(nilai):
    """Angka dari sel: bilangan apa adanya, teks angka (mis. "12500"
    pada tier 3 rekap) diurai jadi bilangan, selain itu None."""
    if isinstance(nilai, bool):
        return None
    if isinstance(nilai, (int, float)):
        return nilai if math.isfinite(nilai) else None
    if isinstance(nilai, str):
        try:
            angka = float(nilai.strip())
        except ValueError:
            return None
        return angka if math.isfinite(angka) else None
    return None


def nilai_harapan_sel(aoa, kolom, baris):
    """Port nilaiHarapanSel: baca sel AOA seed; kolom D baris data = B*C."""
    if baris - 1 < 0 or baris - 1 >= len(aoa):
        return None
    baris_data = aoa[baris - 1]
    if kolom < 0 or kolom >= len(baris_data):
        return None
    langsung = baris_data[kolom]
    angka = _ke_angka(langsung)
    if angka is not None:
        return angka
    if langsung is not None:
        return langsung
    if kolom == 3 and baris >= 2:
        qty = _ke_angka(baris_data[1])
        harga = _ke_angka(baris_data[2])
        if qty is not None and harga is not None:
            return qty * harga
    return None


def _agregat(fungsi, aoa, range_teks, cek=None, daftar_cek=None):
    daftar = parse_range(range_teks)
    if not daftar:
        return None
    total = 0
    hitung = 0
    for a in daftar:
        if cek is not None:
            # Rujukan didahulukan: sel jawaban yang tercakup cek
            # value_each lain (mis. Upah Lembur dari evaluator lembur,
            # Total Setelah Diskon, Kehadiran %) nilainya dari cek itu.
            # Bila tidak ada cek yang mencakup sel itu, rujukan jatuh
            # kembali ke nilai seed — jadi hasilnya sama seperti dulu
            # untuk semua jenis lama. Tanpa ini, agregat atas kolom
            # jawaban memakai nilai seed mentah (mis. B*C untuk kolom D)
            # padahal nilai jawabannya dihitung evaluator lain.
            n = nilai_harapan_kolom_rujukan(cek, aoa, a["kolom"], a["baris"], daftar_cek)
        else:
            n = nilai_harapan_sel(aoa, a["kolom"], a["baris"])
        if isinstance(n, (int, float)) and not isinstance(n, bool) and math.isfinite(n):
            total += n
            hitung += 1
    if not hitung:
        return None
    return total if fungsi == "sum" else total / hitung


def nilai_harapan_kolom_rujukan(cek_ini, aoa, kolom, baris, daftar_cek):
    """Nilai harapan kolom rujukan: pertama dari aturan value_each LAIN
    (bukan ambang) yang mencakup sel itu, kalau tidak ada dari data seed."""
    if daftar_cek:
        for lain in daftar_cek:
            if lain is cek_ini:
                continue
            ev = lain.get("evaluator") or {}
            if lain.get("type") != "value_each" or ev.get("jenis") == "ambang":
                continue
            if any(a["kolom"] == kolom and a["baris"] == baris for a in alamat_sasaran(lain)):
                n = nilai_harapan(lain, aoa, kolom, baris, daftar_cek)
                if n is not None:
                    return n
    return nilai_harapan_sel(aoa, kolom, baris)


def nilai_harapan(cek, aoa, kolom, baris, daftar_cek):
    """Nilai harapan untuk satu aturan cek pada satu sel (evaluator)."""
    ev = cek.get("evaluator")
    if ev is None:
        return None
    jenis = ev.get("jenis")

    if jenis == "tetap":
        return ev.get("nilai")

    if jenis == "agregat":
        return _agregat(str(ev.get("fungsi", "sum")).lower(), aoa, ev.get("range", ""), cek, daftar_cek)

    if jenis == "kali":
        hasil = 1
        for huruf in ev.get("kolom", []):
            idx = kolom_ke_indeks(huruf)
            n = nilai_harapan_sel(aoa, idx, baris)
            if n is None:
                # Kolom jawaban (mis. Bonus % dari IF bertingkat):
                # nilainya dari cek value_each lain yang mencakup sel itu.
                n = nilai_harapan_kolom_rujukan(cek, aoa, idx, baris, daftar_cek)
            if not isinstance(n, (int, float)) or isinstance(n, bool) or not math.isfinite(n):
                return None
            hasil *= n
        return hasil

    if jenis == "rata_kolom":
        total = 0
        daftar_kolom = ev.get("kolom", [])
        for huruf in daftar_kolom:
            n = nilai_harapan_sel(aoa, kolom_ke_indeks(huruf), baris)
            if not isinstance(n, (int, float)) or isinstance(n, bool) or not math.isfinite(n):
                return None
            total += n
        return total / len(daftar_kolom) if daftar_kolom else None

    if jenis == "hitung_kriteria":
        kriteria_daftar = ev.get("kriteria", [])
        kolom_target = []
        for a in alamat_sasaran(cek):
            if a["kolom"] not in kolom_target:
                kolom_target.append(a["kolom"])
        if kolom not in kolom_target:
            return None
        idx = kolom_target.index(kolom)
        if idx >= len(kriteria_daftar):
            return None
        kriteria = kriteria_daftar[idx]
        if baris - 1 < 0 or baris - 1 >= len(aoa):
            return None
        baris_data = aoa[baris - 1]
        kol_awal, kol_akhir = 0, 0
        bagian = str(ev.get("kolom", "")).split(":")
        kol_awal = kolom_ke_indeks(bagian[0])
        kol_akhir = kolom_ke_indeks(bagian[1]) if len(bagian) > 1 else kol_awal
        hitung = 0
        for k in range(kol_awal, kol_akhir + 1):
            if 0 <= k < len(baris_data) and baris_data[k] == kriteria:
                hitung += 1
        return hitung

    if jenis == "jumlah_kolom":
        cek_countif = None
        for lain in daftar_cek or []:
            ev_lain = lain.get("evaluator") or {}
            if (
                lain.get("type") == "value_each"
                and ev_lain.get("jenis") == "hitung_kriteria"
                and any(a["kolom"] == kolom for a in alamat_sasaran(lain))
            ):
                cek_countif = lain
                break
        if cek_countif is None:
            return None
        total = 0
        for b in range(int(ev.get("baris_awal", 2)), int(ev.get("baris_akhir", 11)) + 1):
            n = nilai_harapan(cek_countif, aoa, kolom, b, daftar_cek)
            if n is None:
                return None
            total += n
        return total

    if jenis == "jumlah_kriteria":
        # SUMIF: jumlahkan kolom "range" pada baris yang kolom kriterianya
        # sama dengan kriteria. Dua bentuk "kriteria": satu nilai langsung
        # (teks/angka, 7.6 — untuk sel tunggal, mis. pembilang "bagi"),
        # atau daftar sejajar dengan urutan sel sasaran (seperti
        # hitung_kriteria; dipakai value_each rekap T3).
        kriteria_ev = ev.get("kriteria")
        if isinstance(kriteria_ev, (str, int, float)) and not isinstance(kriteria_ev, bool):
            kriteria = kriteria_ev
        else:
            kriteria_daftar = kriteria_ev or []
            sasaran = alamat_sasaran(cek)
            posisi = None
            for i, a in enumerate(sasaran):
                if a["kolom"] == kolom and a["baris"] == baris:
                    posisi = i
                    break
            if posisi is None or posisi >= len(kriteria_daftar):
                return None
            kriteria = kriteria_daftar[posisi]
        daftar = parse_range(ev.get("range", ""))
        if not daftar:
            return None
        kol_kriteria = kolom_ke_indeks(ev.get("kolom_kriteria", ""))
        total = 0
        hitung = 0
        for a in daftar:
            r = a["baris"]
            if r - 1 < 0 or r - 1 >= len(aoa):
                continue
            baris_data = aoa[r - 1]
            if kol_kriteria >= len(baris_data) or baris_data[kol_kriteria] != kriteria:
                continue
            n = nilai_harapan_sel(aoa, a["kolom"], r)
            if isinstance(n, (int, float)) and not isinstance(n, bool) and math.isfinite(n):
                total += n
                hitung += 1
        return total if hitung else None

    if jenis == "tertimbang":
        # Jumlah berbobot: sum(bobot[i] * kolom[i]) pada baris yang sama.
        total = 0
        daftar_kolom = ev.get("kolom", [])
        bobot = ev.get("bobot", [])
        if len(daftar_kolom) != len(bobot) or not daftar_kolom:
            return None
        for huruf, w in zip(daftar_kolom, bobot):
            n = nilai_harapan_sel(aoa, kolom_ke_indeks(huruf), baris)
            if not isinstance(n, (int, float)) or isinstance(n, bool) or not math.isfinite(n):
                return None
            total += w * n
        return total

    if jenis == "bagi":
        # Pembagian dua nilai harapan. Dua bentuk: (7.6, sesuai skema §4)
        # "pembilang"/"penyebut" sebagai evaluator bersarang (mis. persen
        # = SUMIF kategori / anggaran tetap); atau bentuk lama (7.3)
        # "kolom" rujukan pada baris yang sama dibagi "pembagi" tetap
        # (mis. Hadir / 10 hari).
        if isinstance(ev.get("pembilang"), dict) and isinstance(ev.get("penyebut"), dict):
            a = nilai_harapan({"evaluator": ev.get("pembilang")}, aoa, kolom, baris, daftar_cek)
            b = nilai_harapan({"evaluator": ev.get("penyebut")}, aoa, kolom, baris, daftar_cek)
            if (
                not isinstance(a, (int, float))
                or isinstance(a, bool)
                or not math.isfinite(a)
                or not isinstance(b, (int, float))
                or isinstance(b, bool)
                or not math.isfinite(b)
                or b == 0
            ):
                return None
            return a / b
        nilai_rujukan = nilai_harapan_kolom_rujukan(
            cek, aoa, kolom_ke_indeks(ev.get("kolom", "")), baris, daftar_cek
        )
        pembagi = ev.get("pembagi")
        if (
            not isinstance(nilai_rujukan, (int, float))
            or isinstance(nilai_rujukan, bool)
            or not math.isfinite(nilai_rujukan)
            or not isinstance(pembagi, (int, float))
            or isinstance(pembagi, bool)
            or pembagi == 0
        ):
            return None
        return nilai_rujukan / pembagi

    if jenis == "diskon":
        # Total Setelah Diskon = Total * (1 - Diskon/100).
        total = nilai_harapan_sel(aoa, kolom_ke_indeks(ev.get("kolom_total", "")), baris)
        diskon = nilai_harapan_sel(aoa, kolom_ke_indeks(ev.get("kolom_diskon", "")), baris)
        if (
            not isinstance(total, (int, float))
            or isinstance(total, bool)
            or not math.isfinite(total)
            or not isinstance(diskon, (int, float))
            or isinstance(diskon, bool)
            or not math.isfinite(diskon)
        ):
            return None
        return total * (1 - diskon / 100)

    if jenis == "hitung_bersyarat":
        # COUNTIF satu kriteria atas satu range: hitung sel di range yang
        # memenuhi kriteria (angka dengan operator, teks dengan "=" / "<>").
        daftar = parse_range(ev.get("range", ""))
        operator = str(ev.get("operator", "="))
        kriteria = ev.get("kriteria")
        hitung = 0
        for a in daftar:
            n = nilai_harapan_sel(aoa, a["kolom"], a["baris"])
            if n is None:
                # Sel jawaban (mis. Bonus % dari IF bertingkat): nilainya
                # dari cek value_each lain yang mencakup sel itu.
                n = nilai_harapan_kolom_rujukan(cek, aoa, a["kolom"], a["baris"], daftar_cek)
            if n is None:
                continue
            if (
                isinstance(kriteria, (int, float))
                and not isinstance(kriteria, bool)
                and isinstance(n, (int, float))
                and not isinstance(n, bool)
            ):
                if operator == "=":
                    cocok = angka_sama(n, kriteria)
                elif operator == "<":
                    cocok = n < kriteria
                elif operator == "<=":
                    cocok = n <= kriteria
                elif operator == ">":
                    cocok = n > kriteria
                elif operator == ">=":
                    cocok = n >= kriteria
                elif operator == "<>":
                    cocok = not angka_sama(n, kriteria)
                else:
                    return None
            else:
                teks_n = str(n)
                teks_k = "" if kriteria is None else str(kriteria)
                if operator == "=":
                    cocok = teks_n == teks_k
                elif operator == "<>":
                    cocok = teks_n != teks_k
                else:
                    return None
            if cocok:
                hitung += 1
        return hitung

    if jenis == "hitung_baris_kriteria":
        # COUNTIFS: hitung baris di range yang memenuhi SEMUA pasangan
        # kriteria (7.11). Param: "range" (mis. "A2:B11" — baris yang
        # dipindai), "kriteria" daftar {"kolom", "nilai"} (mis.
        # [{"kolom": "A", "nilai": "Jakarta"}, {"kolom": "B",
        # "nilai": "Elektronik"}]). Nilai dibandingkan persis (teks).
        daftar = parse_range(ev.get("range", ""))
        pasangan = ev.get("kriteria", [])
        if not daftar or not pasangan:
            return None
        baris_terlihat = sorted({a["baris"] for a in daftar})
        hitung = 0
        for r in baris_terlihat:
            if r - 1 < 0 or r - 1 >= len(aoa):
                continue
            baris_data = aoa[r - 1]
            cocok = True
            for p in pasangan:
                idx = kolom_ke_indeks(p.get("kolom", ""))
                if idx >= len(baris_data) or baris_data[idx] != p.get("nilai"):
                    cocok = False
                    break
            if cocok:
                hitung += 1
        return hitung

    if jenis == "teks":
        # Rapikan teks (7.12): bersihkan teks seed kolom "kolom" seperti
        # TRIM + PROPER Excel. Param "bentuk": "rapi" (TRIM+PROPER),
        # "depan" (kata pertama dari nama rapi), "belakang" (sisanya),
        # "sapaan" (awalan + nama depan, mis. "Halo, "). Selalu dihitung
        # dari teks seed (kolom A), bukan dari sel jawaban lain, supaya
        # tiap sel dinilai sendiri terhadap kebenaran.
        idx = kolom_ke_indeks(ev.get("kolom", "A"))
        mentah = nilai_harapan_sel(aoa, idx, baris)
        if not isinstance(mentah, str):
            return None
        kata = mentah.split()
        rapi = " ".join(w[:1].upper() + w[1:].lower() if w else "" for w in kata)
        bentuk = ev.get("bentuk", "rapi")
        if bentuk == "rapi":
            return rapi
        if " " not in rapi:
            return None
        depan, belakang = rapi.split(" ", 1)
        if bentuk == "depan":
            return depan
        if bentuk == "belakang":
            return belakang
        if bentuk == "sapaan":
            return str(ev.get("awalan", "Halo, ")) + depan
        return None

    if jenis == "tanggal":
        # Jatuh tempo (7.13): tanggal dari data seed. Param "bentuk":
        # "gabung" (DATE dari kolom tahun/bulan/tanggal seed),
        # "edate" (EDATE: tanggal rujukan + kolom tempo seed),
        # "kerja" (NETWORKDAYS: hari kerja antara dua tanggal rujukan).
        # Tanggal diwakili nomor seri Excel (hari sejak 1899-12-30),
        # karena itulah nilai cache sel tanggal di .xlsx — dan itulah
        # yang dikembalikan nilai_cache_angka untuk sel datetime.
        bentuk = ev.get("bentuk", "gabung")
        if bentuk == "gabung":
            tahun = nilai_harapan_sel(aoa, kolom_ke_indeks(ev.get("kolom_tahun", "B")), baris)
            bulan = nilai_harapan_sel(aoa, kolom_ke_indeks(ev.get("kolom_bulan", "C")), baris)
            tanggal = nilai_harapan_sel(aoa, kolom_ke_indeks(ev.get("kolom_tanggal", "D")), baris)
            if not all(isinstance(n, (int, float)) and not isinstance(n, bool) for n in (tahun, bulan, tanggal)):
                return None
            try:
                tgl = datetime.date(int(tahun), int(bulan), int(tanggal))
            except ValueError:
                return None
            return tanggal_ke_serial(tgl)
        if bentuk == "edate":
            awal = nilai_harapan_kolom_rujukan(cek, aoa, kolom_ke_indeks(ev.get("kolom_tanggal", "F")), baris, daftar_cek)
            bulan = nilai_harapan_sel(aoa, kolom_ke_indeks(ev.get("kolom_bulan", "E")), baris)
            if not isinstance(awal, (int, float)) or isinstance(awal, bool):
                return None
            if not isinstance(bulan, (int, float)) or isinstance(bulan, bool):
                return None
            return tanggal_ke_serial(tambah_bulan(serial_ke_tanggal(awal), int(bulan)))
        if bentuk == "kerja":
            awal = nilai_harapan_kolom_rujukan(cek, aoa, kolom_ke_indeks(ev.get("kolom_awal", "F")), baris, daftar_cek)
            akhir = nilai_harapan_kolom_rujukan(cek, aoa, kolom_ke_indeks(ev.get("kolom_akhir", "G")), baris, daftar_cek)
            if not isinstance(awal, (int, float)) or isinstance(awal, bool):
                return None
            if not isinstance(akhir, (int, float)) or isinstance(akhir, bool):
                return None
            return hari_kerja(serial_ke_tanggal(awal), serial_ke_tanggal(akhir))
        return None

    if jenis == "kurang":
        # Selisih dua nilai harapan (evaluator bersarang), mis. COUNTIF
        # "<10" dikurangi COUNTIF "=0" untuk rentang 1-9.
        a = nilai_harapan({"evaluator": ev.get("a")}, aoa, kolom, baris, daftar_cek)
        b = nilai_harapan({"evaluator": ev.get("b")}, aoa, kolom, baris, daftar_cek)
        if a is None or b is None:
            return None
        return a - b

    if jenis == "ambang":
        nilai_rujukan = nilai_harapan_kolom_rujukan(
            cek, aoa, kolom_ke_indeks(ev.get("kolom", "")), baris, daftar_cek
        )
        if not isinstance(nilai_rujukan, (int, float)) or isinstance(nilai_rujukan, bool) or not math.isfinite(nilai_rujukan):
            return None
        ambang = ev.get("ambang")
        op = ev.get("operator")
        if op == ">=":
            kondisi = nilai_rujukan >= ambang
        elif op == ">":
            kondisi = nilai_rujukan > ambang
        elif op == "<=":
            kondisi = nilai_rujukan <= ambang
        elif op == "<":
            kondisi = nilai_rujukan < ambang
        elif op == "=":
            kondisi = angka_sama(nilai_rujukan, ambang)
        elif op == "<>":
            kondisi = not angka_sama(nilai_rujukan, ambang)
        else:
            return None
        return ev.get("maka") if kondisi else ev.get("selain")

    if jenis == "if_bertingkat":
        # IF bertingkat (7.7): bandingkan nilai rujukan kolom dengan
        # daftar batas dari yang terbesar; batas pertama yang terpenuhi
        # (>= batas) menentukan nilai; bila tidak ada yang terpenuhi,
        # pakai "lainnya". Daftar "tingkat" di aturan harus urut dari
        # batas terbesar ke terkecil.
        nilai_rujukan = nilai_harapan_kolom_rujukan(
            cek, aoa, kolom_ke_indeks(ev.get("kolom", "")), baris, daftar_cek
        )
        if not isinstance(nilai_rujukan, (int, float)) or isinstance(nilai_rujukan, bool) or not math.isfinite(nilai_rujukan):
            return None
        for tingkat in ev.get("tingkat", []):
            batas = tingkat.get("batas")
            if isinstance(batas, (int, float)) and not isinstance(batas, bool) and nilai_rujukan >= batas:
                return tingkat.get("nilai")
        return ev.get("lainnya")

    if jenis == "lembur":
        # Upah lembur (7.8): jam pertama (<= jam_awal) dikali kali_awal,
        # jam berikutnya dikali kali_lanjut. Jam dan tarif dibaca dari
        # kolom seed pada baris yang sama.
        jam = nilai_harapan_sel(aoa, kolom_ke_indeks(ev.get("jam", "")), baris)
        if jam is None:
            jam = nilai_harapan_kolom_rujukan(
                cek, aoa, kolom_ke_indeks(ev.get("jam", "")), baris, daftar_cek
            )
        tarif = nilai_harapan_sel(aoa, kolom_ke_indeks(ev.get("tarif", "")), baris)
        if tarif is None:
            tarif = nilai_harapan_kolom_rujukan(
                cek, aoa, kolom_ke_indeks(ev.get("tarif", "")), baris, daftar_cek
            )
        jam_awal = ev.get("jam_awal", 1)
        kali_awal = ev.get("kali_awal", 1.5)
        kali_lanjut = ev.get("kali_lanjut", 2)
        if (
            not isinstance(jam, (int, float))
            or isinstance(jam, bool)
            or not math.isfinite(jam)
            or not isinstance(tarif, (int, float))
            or isinstance(tarif, bool)
            or not math.isfinite(tarif)
        ):
            return None
        if jam <= jam_awal:
            return jam * tarif * kali_awal
        return tarif * kali_awal * jam_awal + (jam - jam_awal) * tarif * kali_lanjut

    if jenis == "jual":
        # Harga jual (7.9): ROUND(pokok*(1+markup), pembulatan).
        # Dipakai Decimal (setengah menjauh dari nol, seperti ROUND
        # Excel) supaya hasilnya eksak. Pokok dan markup dibaca dari
        # kolom seed pada baris yang sama.
        pokok = nilai_harapan_sel(aoa, kolom_ke_indeks(ev.get("pokok", "B")), baris)
        if pokok is None:
            pokok = nilai_harapan_kolom_rujukan(
                cek, aoa, kolom_ke_indeks(ev.get("pokok", "B")), baris, daftar_cek
            )
        markup = nilai_harapan_sel(aoa, kolom_ke_indeks(ev.get("markup", "C")), baris)
        if markup is None:
            markup = nilai_harapan_kolom_rujukan(
                cek, aoa, kolom_ke_indeks(ev.get("markup", "C")), baris, daftar_cek
            )
        if (
            not isinstance(pokok, (int, float))
            or isinstance(pokok, bool)
            or not math.isfinite(pokok)
            or not isinstance(markup, (int, float))
            or isinstance(markup, bool)
            or not math.isfinite(markup)
        ):
            return None
        from decimal import Decimal, ROUND_HALF_UP

        digit = ev.get("pembulatan", -2)
        # Kuantum = 10^(-digit): digit -2 -> 1E+2 (ratusan terdekat).
        hasil = (Decimal(str(pokok)) * (Decimal(1) + Decimal(str(markup)))).quantize(
            Decimal(1).scaleb(-digit), rounding=ROUND_HALF_UP
        )
        return float(hasil)

    if jenis == "cari":
        # Cari harga (7.10): harga satuan dari tabel acuan — kunci
        # dibaca dari kolom seed pada baris yang sama, dicari di kolom
        # acuan (baris_awal..baris_akhir), nilainya dari kolom nilai.
        kunci = None
        idx_kunci = kolom_ke_indeks(ev.get("kolom_kunci", "A"))
        if 0 <= baris - 1 < len(aoa):
            baris_data = aoa[baris - 1]
            if 0 <= idx_kunci < len(baris_data):
                kunci = baris_data[idx_kunci]
        if kunci is None:
            return None
        idx_acuan = kolom_ke_indeks(ev.get("kolom_acuan", "F"))
        idx_nilai = kolom_ke_indeks(ev.get("kolom_nilai", "G"))
        for r in range(int(ev.get("baris_awal", 2)), int(ev.get("baris_akhir", 21)) + 1):
            if r - 1 < 0 or r - 1 >= len(aoa):
                continue
            baris_acuan = aoa[r - 1]
            if idx_acuan < len(baris_acuan) and baris_acuan[idx_acuan] == kunci:
                if idx_nilai < len(baris_acuan):
                    n = _ke_angka(baris_acuan[idx_nilai])
                    if isinstance(n, (int, float)) and not isinstance(n, bool) and math.isfinite(n):
                        return n
                return None
        return None

    return None


# ---------------------------------------------------------------------------
# Label & detail centang
# ---------------------------------------------------------------------------

def label_cek(cek, nama_sheet):
    if cek.get("label"):
        return cek["label"]
    sasaran = teks_sasaran(cek)
    tipe = cek.get("type")
    if tipe == "value":
        return "Nilai " + sasaran + " sesuai harapan"
    if tipe == "value_each":
        return "Nilai " + sasaran + " benar di semua baris"
    if tipe == "is_formula":
        return sasaran + " diisi rumus, bukan angka ketikan"
    if tipe == "formula_uses":
        return "Rumus " + sasaran + " memakai " + " atau ".join(cek.get("functions") or [])
    if tipe == "no_errors":
        return "Tidak ada sel error di sheet " + nama_sheet
    if tipe == "urutan":
        return "Tabel terurut " + teks_sasaran(cek)
    if tipe == "filter_aktif":
        return "Filter otomatis terpasang " + teks_sasaran(cek)
    if tipe == "format_angka":
        return "Format " + str(cek.get("format", "")) + " terpasang " + teks_sasaran(cek)
    return "Cek " + str(tipe) + (" " + sasaran if sasaran else "")


def data_diubah(lembar, aoa, daftar_cek, batas_waktu=None):
    """Sel sumber tak-kosong di luar range cek berubah? Baris ringkasan
    (labelnya "Total", "Rata-rata", atau "Subtotal") dilewati — hanya
    baris data yang dibandingkan."""
    tercakup = set()
    for cek in daftar_cek or []:
        for a in alamat_sasaran(cek):
            tercakup.add((a["kolom"], a["baris"]))
    for baris in range(2, len(aoa) + 1):
        if batas_waktu is not None:
            batas_waktu.periksa()
        if baris - 1 >= len(aoa):
            continue
        baris_data = aoa[baris - 1]
        label = baris_data[0] if baris_data else None
        if isinstance(label, str) and (
            label.startswith("Total") or label.startswith("Rata-rata") or label.startswith("Subtotal")
        ):
            continue
        for kolom in range(len(baris_data)):
            if (kolom, baris) in tercakup:
                continue
            mentah = baris_data[kolom]
            if mentah is None or mentah == "":
                continue
            sel = ambil_sel(lembar, kolom, baris)
            if isinstance(mentah, str):
                # Sel sumber bertipe teks (nama, status, kategori, harga
                # teks tier 3): bandingkan sebagai teks, jangan dikira angka.
                teks_aktual = "" if sel is None or sel.nilai is None else str(sel.nilai)
                if teks_aktual != mentah:
                    return True
                continue
            harapan = nilai_harapan_sel(aoa, kolom, baris)
            if isinstance(harapan, (int, float)) and not isinstance(harapan, bool):
                aktual = nilai_cache_angka(sel)
                if aktual is None or not angka_sama(aktual, harapan):
                    return True
            else:
                teks_aktual = "" if sel is None or sel.nilai is None else str(sel.nilai)
                teks_harapan = "" if harapan is None else str(harapan)
                if teks_aktual != teks_harapan:
                    return True
    return False


# ---------------------------------------------------------------------------
# Mesin utama
# ---------------------------------------------------------------------------

def _gagal_semua(daftar_cek, nama_sheet, detail):
    return {
        "skor": 0,
        "lulus": False,
        "centang": [
            {
                "label": label_cek(cek, nama_sheet),
                "lulus": False,
                "poin": 0,
                "poinMaks": cek.get("points") or 0,
                "detail": detail,
            }
            for cek in daftar_cek
        ],
        "kode": ["altered"],
    }


def periksa_lembar(lembar, seed, aturan, batas_waktu=None, *, tier=1):
    """Periksa satu lembar (sheet) dengan aturan cek. Mirip
    periksaWorkbook di JS; lembar=None berarti sheet tidak ada.
    batas_waktu (punya metode periksa()) membatasi waktu proses (3.5).
    ``tier`` memilih data seed dan aturan cek tier itu."""
    nama_sheet = (aturan or {}).get("sheet") or "Data"
    batas_lulus = aturan.get("pass") if isinstance(aturan.get("pass"), (int, float)) else 70
    daftar_cek = aturan.get("checks") if isinstance(aturan.get("checks"), list) else []
    tugas_id = (aturan or {}).get("tugas")

    if not jenis_dikenal(tugas_id):
        return _gagal_semua(daftar_cek, nama_sheet, "Aturan cek untuk tugas ini tidak dikenal.")
    if lembar is None:
        return _gagal_semua(daftar_cek, nama_sheet, f"Sheet \u201c{nama_sheet}\u201d tidak ditemukan di file.")

    aoa = buat_data_tugas(tugas_id, seed, tier)
    kode_ada = set()

    def tandai(kode):
        kode_ada.add(kode)

    if data_diubah(lembar, aoa, daftar_cek, batas_waktu):
        tandai("altered")

    skor = 0
    centang = []
    for cek in daftar_cek:
        if batas_waktu is not None:
            batas_waktu.periksa()
        poin_maks = cek.get("points") or 0
        lulus = False
        detail = ""
        tipe = cek.get("type")

        if tipe == "value":
            sasaran = alamat_sasaran(cek)
            target = sasaran[0] if sasaran else None
            sel = ambil_sel(lembar, target["kolom"], target["baris"]) if target else None
            harapan = nilai_harapan(cek, aoa, target["kolom"], target["baris"], daftar_cek) if target else None
            if sel_punya_rumus(sel) and cache_kosong(sel):
                tandai("nocache")
            aktual = nilai_cache_angka(sel)
            if harapan is not None and aktual is not None and angka_sama(aktual, harapan):
                lulus = True
                detail = teks_sasaran(cek) + " = " + format_angka(aktual) + ", sesuai harapan."
            elif aktual is None:
                detail = (
                    "Nilai " + teks_sasaran(cek) + " tidak bisa dibaca"
                    + (" (diharapkan " + format_angka(harapan) + ")" if harapan is not None else "")
                    + "."
                )
            else:
                if harapan is not None:
                    tandai("sum")
                detail = (
                    teks_sasaran(cek) + " = " + format_angka(aktual)
                    + ", diharapkan " + format_angka(harapan) + "."
                )

        elif tipe == "value_each":
            sasaran = alamat_sasaran(cek)
            benar = 0
            ada_salah_terbaca = False
            for a in sasaran:
                sel = ambil_sel(lembar, a["kolom"], a["baris"])
                if sel_punya_rumus(sel) and cache_kosong(sel):
                    tandai("nocache")
                harapan = nilai_harapan(cek, aoa, a["kolom"], a["baris"], daftar_cek)
                if isinstance(harapan, str):
                    if sel is not None and not sel.error and isinstance(sel.nilai, str) and sel.nilai != "":
                        if sel.nilai == harapan:
                            benar += 1
                        else:
                            ada_salah_terbaca = True
                    elif sel_berisi_angka(sel):
                        ada_salah_terbaca = True
                    continue
                aktual = nilai_cache_angka(sel)
                if harapan is not None and aktual is not None:
                    if angka_sama(aktual, harapan):
                        benar += 1
                    else:
                        ada_salah_terbaca = True
            lulus = len(sasaran) > 0 and benar == len(sasaran)
            if not lulus and ada_salah_terbaca:
                semua_baris_total = len(sasaran) > 0 and all(a["baris"] >= 12 for a in sasaran)
                tandai("sum" if semua_baris_total else "rowval")
            detail = f"{benar} dari {len(sasaran)} sel benar."

        elif tipe == "is_formula":
            sasaran = alamat_sasaran(cek)
            berumus = 0
            ada_hard = False
            for a in sasaran:
                sel = ambil_sel(lembar, a["kolom"], a["baris"])
                if sel_punya_rumus(sel):
                    berumus += 1
                elif sel_berisi_angka(sel):
                    ada_hard = True
            if ada_hard:
                tandai("hard")
            lulus = len(sasaran) > 0 and berumus == len(sasaran)
            detail = f"{berumus} dari {len(sasaran)} sel berisi rumus."

        elif tipe == "formula_uses":
            sasaran = alamat_sasaran(cek)
            diizinkan = [str(f).upper() for f in (cek.get("functions") or [])]
            semua_ok = len(sasaran) > 0
            terdeteksi = []
            for a in sasaran:
                sel = ambil_sel(lembar, a["kolom"], a["baris"])
                if sel_punya_rumus(sel):
                    fungsi = nama_fungsi_rumus(sel.rumus)
                    for f in fungsi:
                        if f not in terdeteksi:
                            terdeteksi.append(f)
                    if not any(f in diizinkan for f in fungsi):
                        semua_ok = False
                        tandai("sum")
                elif sel_berisi_angka(sel):
                    semua_ok = False
                    tandai("hard")
                else:
                    semua_ok = False
            lulus = semua_ok
            detail = (
                "Fungsi terdeteksi: " + ", ".join(terdeteksi)
                + " (diizinkan: " + ", ".join(diizinkan) + ")."
                if terdeteksi
                else "Tidak ada rumus di " + teks_sasaran(cek) + "."
            )

        elif tipe == "no_errors":
            sel_error = []
            for (kolom, baris), sel in lembar.sel.items():
                if sel.error:
                    sel_error.append(nama_sel(kolom, baris))
            lulus = len(sel_error) == 0
            if not lulus:
                tandai("err")
            detail = "Tidak ada sel error." if lulus else "Sel error ditemukan: " + ", ".join(sel_error) + "."

        elif tipe == "urutan":
            sasaran = alamat_sasaran(cek)
            baris_no = sorted({a["baris"] for a in sasaran})
            kolom_range = sorted({a["kolom"] for a in sasaran})
            kolom_kunci = (
                kolom_ke_indeks(cek["kolom"])
                if cek.get("kolom")
                else (sasaran[0]["kolom"] if sasaran else 0)
            )
            arah = str(cek.get("arah", "naik")).lower()
            # 1) Kunci terurut pada arah yang diminta.
            kunci = []
            for b in baris_no:
                sel = ambil_sel(lembar, kolom_kunci, b)
                nilai = None
                if sel is not None:
                    nilai = nilai_cache_angka(sel)
                    if nilai is None and isinstance(sel.nilai, str) and sel.nilai != "":
                        nilai = sel.nilai
                kunci.append(nilai)
            terurut = True
            for i in range(len(kunci) - 1):
                a, b = kunci[i], kunci[i + 1]
                if a is None or b is None:
                    terurut = False
                    break
                if isinstance(a, (int, float)) and isinstance(b, (int, float)):
                    benar = a <= b if arah == "naik" else a >= b
                else:
                    sa, sb = str(a), str(b)
                    benar = sa <= sb if arah == "naik" else sa >= sb
                if not benar:
                    terurut = False
                    break
            # 2) Baris tetap utuh: multiset baris file sama dengan multiset
            # baris referensi (tidak ada sel yang tertukar antarbaris).
            def _kanonis(v):
                n = _ke_angka(v)
                return ("n", n) if n is not None else ("t", "" if v is None else str(v))

            rujukan = sorted(
                tuple(
                    _kanonis(aoa[b - 1][k] if k < len(aoa[b - 1]) else None)
                    for k in kolom_range
                )
                for b in baris_no
                if 0 < b <= len(aoa)
            )
            aktual = []
            for b in baris_no:
                baris_file = []
                for k in kolom_range:
                    sel = ambil_sel(lembar, k, b)
                    baris_file.append(None if sel is None else sel.nilai)
                aktual.append(tuple(_kanonis(v) for v in baris_file))
            utuh = sorted(aktual) == rujukan
            lulus = terurut and utuh
            if not lulus:
                tandai("urutan")
            if lulus:
                detail = "Tabel terurut " + ("menaik" if arah == "naik" else "menurun") + " dan baris utuh."
            elif not terurut:
                detail = "Tabel belum terurut seperti yang diminta."
            else:
                detail = "Tabel terurut, tapi ada baris yang tertukar isinya."

        elif tipe == "filter_aktif":
            sasaran = alamat_sasaran(cek)
            ref_filter = getattr(lembar, "filter_ref", None)
            lulus = False
            if ref_filter:
                daftar_filter = parse_range(ref_filter)
                tercakup = {(a["kolom"], a["baris"]) for a in daftar_filter}
                lulus = bool(sasaran) and all(
                    (a["kolom"], a["baris"]) in tercakup for a in sasaran
                )
            if not lulus:
                tandai("filter")
            detail = (
                "Filter otomatis terpasang."
                if lulus
                else "Filter otomatis belum terpasang pada tabel."
            )

        elif tipe == "format_angka":
            # Format angka terpasang pada semua sel sasaran (7.6):
            # "mata_uang" = format mengandung "Rp", "persen" = mengandung
            # "%", "tanggal" (7.13) = format mengandung token tanggal
            # ("y" atau "d" sesudah membuang teks dalam kutip) — mis.
            # "yyyy-mm-dd" atau "dd/mm/yyyy". Sel yang tidak ada di file
            # (kosong) ikut gagal.
            sasaran = alamat_sasaran(cek)
            bentuk = str(cek.get("format", "")).lower()
            cocok = 0
            for a in sasaran:
                sel = ambil_sel(lembar, a["kolom"], a["baris"])
                fmt = "" if sel is None or sel.format is None else str(sel.format)
                if bentuk == "mata_uang":
                    ok = "Rp" in fmt
                elif bentuk == "persen":
                    ok = "%" in fmt
                elif bentuk == "tanggal":
                    bersih = re.sub(r'"[^"]*"', "", fmt).lower()
                    ok = "y" in bersih or "d" in bersih
                else:
                    ok = False
                if ok:
                    cocok += 1
            lulus = len(sasaran) > 0 and cocok == len(sasaran)
            if not lulus:
                tandai("format")
            detail = (
                f"{cocok} dari {len(sasaran)} sel berformat "
                + ("Rupiah." if bentuk == "mata_uang" else "persen." if bentuk == "persen" else "tanggal." if bentuk == "tanggal" else "tidak dikenal.")
                if lulus
                else f"Hanya {cocok} dari {len(sasaran)} sel berformat "
                + ("Rupiah." if bentuk == "mata_uang" else "persen." if bentuk == "persen" else "tanggal." if bentuk == "tanggal" else "tidak dikenal.")
            )

        else:
            detail = "Jenis cek belum didukung: " + str(tipe) + "."

        poin = poin_maks if lulus else 0
        skor += poin
        centang.append(
            {"label": label_cek(cek, nama_sheet), "lulus": lulus, "poin": poin, "poinMaks": poin_maks, "detail": detail}
        )

    return {
        "skor": skor,
        "lulus": skor >= batas_lulus,
        "centang": centang,
        "kode": [k for k in URUTAN_KODE if k in kode_ada],
    }


def periksa_bytes(data, seed, aturan, batas_waktu=None, *, tier=1):
    """Periksa bytes file .xlsx dengan aturan cek."""
    nama_sheet = (aturan or {}).get("sheet") or "Data"
    daftar_cek = (aturan or {}).get("checks") or []
    butuh_filter = any(cek.get("type") == "filter_aktif" for cek in daftar_cek)
    lembar = muat_lembar(data, nama_sheet, butuh_filter=butuh_filter)
    return periksa_lembar(lembar, seed, aturan, batas_waktu, tier=tier)


def muat_aturan(tugas_id, tier=1):
    """Muat aturan cek JSON untuk satu jenis tugas dan satu tier.

    Tier 1 memakai nama file dari registri; tier 2/3 memakai file yang
    sama dengan akhiran ``_t2``/``_t3`` sebelum ``.json``. Tier harus
    terdaftar di entri registri jenis itu."""
    entri = ambil_jenis(tugas_id)
    if tier not in (entri.get("tier") or [1]):
        raise ValueError(f"Tier {tier} tidak tersedia untuk tugas {tugas_id}")
    nama_file = entri["aturan"]
    if tier != 1:
        if nama_file.endswith(".json"):
            nama_file = nama_file[:-5] + f"_t{tier}.json"
        else:
            nama_file = nama_file + f"_t{tier}"
    path = _DIR_RULES / nama_file
    with open(path, encoding="utf-8") as f:
        return json.load(f)


# ---------------------------------------------------------------------------
# Penilaian tantangan katalog (jalur pengerjaan langkah 4)
# ---------------------------------------------------------------------------
# Rule file tantangan: backend/rules/tantangan/<kode>.json
#   {"tugas": "<kode>", "pass": <skor_minimum>, "checks": [
#     {"type": "value"|"teks", "sheet": "<nama sheet>",
#      "cell": "D12", "nilai": <harapan literal>,
#      "points": <poin>, "label": "..."},
#     {"type": "value"|"teks", "sheet": "...",
#      "range": "D2:D11",
#      "nilai": [<harapan per sel, urutan baris-mayor>], ...},
#     {"type": "teks_tepat", "sheet": "...", "cell": "A4",
#      "nilai": "<harapan persis, peka huruf/spasi>", ...},
#     {"type": "kosong", "sheet": "...", "range": "A75:C84", ...},
#   ]}
# Berbeda dari tugas harian: harapan berupa nilai literal dari
# meta.json (bukan dihitung dari seed), tiap cek membawa sheet-nya
# sendiri (jawaban tantangan tersebar di beberapa sheet), dan tidak
# ada regenerasi data. Anti-ubah-data (bandingkan sel bukan-jawaban
# dengan template) dikerjakan endpoint /tantangan/periksa (langkah 5)
# karena template-nya ada di server. Tipe "teks" membandingkan isi
# sel sebagai teks (abaikan spasi ujung + besar-kecil huruf);
# "teks_tepat" membandingkan persis (peka huruf + spasi) — untuk
# jawaban yang memang soal ketepatan penulisan (mis. judul kolom
# M-20); "kosong" menuntut sel kosong — untuk baris duplikat yang
# harus dihapus (mis. S-12).


def _teks_sama(aktual, harapan):
    """Bandingkan sebagai teks: abaikan spasi ujung + besar-kecil."""
    if aktual is None or harapan is None:
        return False
    return str(aktual).strip().lower() == str(harapan).strip().lower()


def muat_aturan_tantangan(kode):
    """Muat rule file satu tantangan katalog. ValueError bila kode
    tidak dikenal (bukan huruf/angka/-/_) atau file tidak ada."""
    kode = (kode or "").strip()
    if not kode or not re.fullmatch(r"[A-Za-z0-9_-]+", kode):
        raise ValueError(f"Kode tantangan tidak dikenal: {kode!r}")
    path = _DIR_RULES / "tantangan" / f"{kode}.json"
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def periksa_tantangan_bytes(data, aturan):
    """Periksa bytes file .xlsx jawaban tantangan dengan rule file.
    Bentuk hasil sama seperti periksa_lembar: {skor, lulus, centang,
    kode}. "value" memakai toleransi angka yang sama (angka_sama,
    0,01; harapan string diurai jadi angka bila bisa — sebagian
    meta.json menyimpan angka sebagai string); "teks" memakai
    _teks_sama; "teks_tepat" membandingkan string persis; "kosong"
    menuntut sel kosong (tanpa nilai maupun rumus). Range: semua sel
    harus cocok (seperti value_each).
    Sheet yang tidak ada di file membuat ceknya gagal, bukan error.
    """
    daftar_cek = (aturan or {}).get("checks")
    if not isinstance(daftar_cek, list):
        daftar_cek = []
    batas_lulus = aturan.get("pass")
    if not isinstance(batas_lulus, (int, float)):
        batas_lulus = 70
    lembar_per_sheet = {}
    kode_ada = set()

    def nilai_sel(nama_sheet, alamat):
        if nama_sheet not in lembar_per_sheet:
            lembar_per_sheet[nama_sheet] = muat_lembar(data, nama_sheet)
        lembar = lembar_per_sheet[nama_sheet]
        if lembar is None:
            return None
        return ambil_sel(lembar, alamat["kolom"], alamat["baris"])

    skor = 0
    centang = []
    for cek in daftar_cek:
        poin_maks = cek.get("points") or 0
        tipe = cek.get("type")
        nama_sheet = cek.get("sheet") or "Data"
        sasaran = alamat_sasaran(cek)
        harapan = cek.get("nilai")
        if isinstance(harapan, list):
            harapan_per_sel = harapan
        elif sasaran:
            harapan_per_sel = [harapan] * len(sasaran)
        else:
            harapan_per_sel = []
        lulus = False
        if (
            tipe not in ("value", "teks", "teks_tepat", "kosong")
            or not sasaran
            or len(harapan_per_sel) != len(sasaran)
        ):
            detail = "Jenis cek belum didukung: " + str(tipe) + "."
        else:
            benar = 0
            for a, h in zip(sasaran, harapan_per_sel):
                sel = nilai_sel(nama_sheet, a)
                if sel_punya_rumus(sel) and cache_kosong(sel):
                    kode_ada.add("nocache")
                if tipe == "value":
                    aktual = nilai_cache_angka(sel)
                    if isinstance(h, str):
                        try:
                            h = float(h)
                        except ValueError:
                            h = None
                    if h is not None and aktual is not None and angka_sama(aktual, h):
                        benar += 1
                elif tipe == "teks":
                    if (
                        sel is not None
                        and not sel.error
                        and sel.nilai not in (None, "")
                        and _teks_sama(sel.nilai, h)
                    ):
                        benar += 1
                elif tipe == "teks_tepat":
                    if (
                        sel is not None
                        and not sel.error
                        and sel.nilai not in (None, "")
                        and str(sel.nilai) == str(h)
                    ):
                        benar += 1
                else:  # kosong
                    if sel is None or (
                        sel.nilai in (None, "") and not sel_punya_rumus(sel)
                    ):
                        benar += 1
            lulus = len(sasaran) > 0 and benar == len(sasaran)
            detail = f"{benar} dari {len(sasaran)} sel benar."
        poin = poin_maks if lulus else 0
        skor += poin
        centang.append(
            {
                "label": label_cek(cek, nama_sheet),
                "lulus": lulus,
                "poin": poin,
                "poinMaks": poin_maks,
                "detail": detail,
            }
        )

    return {
        "skor": skor,
        "lulus": skor >= batas_lulus,
        "centang": centang,
        "kode": [k for k in URUTAN_KODE if k in kode_ada],
    }


def data_tantangan_diubah(template_bytes, data, aturan):
    """Sel sumber di template tantangan diubah pemain? Bandingkan
    tiap sel tak-kosong di template yang BUKAN sel jawaban (menurut
    rule file) dengan sel yang sama di file pemain. Sel berumus
    dibandingkan rumusnya saja (dinormalisasi: tanpa spasi +
    huruf besar — nilai cache boleh berbeda karena file pemain
    disimpan Excel/Sheets yang menghitung ulang); sel literal
    dibandingkan nilainya (angka pakai toleransi 0,01 lewat
    nilai_cache_angka, teks persis). Sel template yang dihapus
    pemain ikut terhitung; sheet yang hilang di file pemain juga.
    Sheet tambahan di file pemain diabaikan (tidak memengaruhi
    penilaian). Template yang tidak bisa dibaca -> False (jangan
    memblokir penilaian karena berkas pembanding rusak)."""
    jawaban = {}
    for cek in (aturan or {}).get("checks") or []:
        sheet = cek.get("sheet") or "Data"
        jawaban.setdefault(sheet, set())
        for a in alamat_sasaran(cek):
            jawaban[sheet].add((a["kolom"], a["baris"]))
    try:
        wb = load_workbook(io.BytesIO(template_bytes), data_only=False, read_only=True)
        nama_sheet = list(wb.sheetnames)
        wb.close()
    except Exception:
        return False
    for nama in nama_sheet:
        lembar_template = muat_lembar(template_bytes, nama)
        if lembar_template is None:
            continue
        lembar_pemain = muat_lembar(data, nama)
        if lembar_pemain is None:
            return True
        for (kolom, baris), sel_t in lembar_template.sel.items():
            if (kolom, baris) in jawaban.get(nama, set()):
                continue
            if (
                sel_t.rumus is None
                and (sel_t.nilai is None or sel_t.nilai == "")
                and not sel_t.error
            ):
                continue
            sel_p = ambil_sel(lembar_pemain, kolom, baris)
            if sel_t.rumus is not None:
                rumus_t = "".join(str(sel_t.rumus).split()).upper()
                rumus_p = (
                    "".join(str(sel_p.rumus).split()).upper()
                    if sel_p is not None and sel_p.rumus is not None
                    else None
                )
                if rumus_p != rumus_t:
                    return True
                continue
            if sel_p is None or sel_p.error != sel_t.error:
                return True
            angka_t = nilai_cache_angka(sel_t)
            angka_p = nilai_cache_angka(sel_p)
            if angka_t is not None or angka_p is not None:
                if angka_t is None or angka_p is None or not angka_sama(angka_t, angka_p):
                    return True
            else:
                teks_t = "" if sel_t.nilai is None else str(sel_t.nilai)
                teks_p = "" if sel_p.nilai is None else str(sel_p.nilai)
                if teks_t != teks_p:
                    return True
    return False

