# Polish X-01 following the Claude-polished M-01 example:
# Forest Cream palette, Arial, sheet protection without password,
# print setup (landscape A3, fit, footer), yellow answer cells unlocked,
# green auto-formula cells, cross-check instructions.
# All original values and formulas are preserved exactly; only the
# Instruksi sheet is restructured (same texts, M-01 layout).
import copy
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, Protection
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.protection import SheetProtection

SRC = "/home/hatch/workspace/goals/office-quest/files/contoh-tantangan-ekstra-sulit-x-01-office-quest/.src/original-x-01-backup.xlsx"
OUT = "/home/hatch/workspace/goals/office-quest/files/contoh-tantangan-ekstra-sulit-x-01-office-quest/contoh-tantangan-ekstra-sulit-x-01-office-quest.xlsx"

DARK = "0F2A24"; CREAM = "F2EEE3"; GOLD = "D8C28A"; SAGE = "8FA39B"
SAGE_TXT = "4F625B"; WHITE = "FFFFFF"; YELLOW = "FFF1A8"; GREEN = "DCE8C8"

def F(sz=11, bold=False, color=DARK):
    return Font(name="Arial", size=sz, bold=bold, color=color)
def fill(hexcolor):
    return PatternFill("solid", fgColor=hexcolor)
thin_sage = Side(style="thin", color=SAGE)
hair_sage = Side(style="hair", color=SAGE)
med_gold = Side(style="medium", color=GOLD)
no_side = Side(style=None)

def data_border(first, last):
    return Border(left=thin_sage if first else no_side,
                    right=thin_sage if last else no_side,
                    top=no_side, bottom=hair_sage)
def total_border(first, last):
    return Border(left=thin_sage if first else no_side,
                    right=thin_sage if last else no_side,
                    top=med_gold, bottom=hair_sage)

def protect(ws):
    ws.protection = SheetProtection(
        sheet=True, objects=False, scenarios=False, formatCells=True,
        formatColumns=False, formatRows=False, insertColumns=True,
        insertRows=True, insertHyperlinks=True, deleteColumns=True,
        deleteRows=True, selectLockedCells=False, selectUnlockedCells=False,
        sort=True, autoFilter=False, pivotTables=True)
    ws.sheet_view.showGridLines = False

def print_setup(ws, area, titles="$1:$2", fit_h=1):
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = 9
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = fit_h
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.5; ws.page_margins.right = 0.5
    ws.page_margins.top = 0.6; ws.page_margins.bottom = 0.7
    ws.page_margins.header = 0.5; ws.page_margins.footer = 0.5
    ws.oddFooter.right.text = "Halaman &P dari &N"
    ws.oddFooter.right.size = 9
    ws.oddFooter.right.font = "Arial"
    ws.print_title_rows = titles
    ws.print_area = area

def style_title(ws, last_col_letter, font_size=16):
    ws.row_dimensions[1].height = 34
    ncol = openpyxl.utils.column_index_from_string(last_col_letter)
    for idx, c in enumerate(ws[1], start=1):
        if idx > ncol: break
        c.font = F(font_size, bold=True, color=CREAM)
        c.fill = fill(DARK)
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1, wrap_text=True)

def style_header(ws, row, last_col_idx, height=30):
    ws.row_dimensions[row].height = height
    for idx, c in enumerate(ws[row], start=1):
        if idx > last_col_idx: break
        c.font = F(11, bold=True, color=CREAM)
        c.fill = fill(DARK)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = Border(bottom=med_gold)

def style_data_cell(c, first, last, alt, halign, fmt="General"):
    c.font = F(11)
    c.fill = fill(CREAM if alt else WHITE)
    c.alignment = Alignment(horizontal=halign, vertical="center",
                            wrap_text=(halign == "left"))
    c.number_format = fmt
    c.border = data_border(first, last)
    c.protection = Protection(locked=True)

wb = openpyxl.load_workbook(SRC)
wb.properties.title = "X-01 — Investigasi Fraud Pengadaan: Pencocokan Tiga Arah"
wb.properties.creator = "Office Quest"

# ---------- generic data sheets ----------
# name: (ncols, last_data_row, total_row or None, total_label_col_idx,
#        per-col (halign, fmt))
MONEY = "#,##0"
sheets_spec = {
    "Data_PO": (8, 22, 23, 7, [
        ("center","General"),("center","General"),("left","General"),
        ("center","General"),("left","General"),("center",MONEY),
        ("right",MONEY),("right",MONEY)]),
    "Data_Penerimaan": (7, 22, None, None, [
        ("center","General"),("center","General"),("center","General"),
        ("left","General"),("center","General"),("center",MONEY),
        ("left","General")]),
    "Data_Faktur": (8, 23, 24, 7, [
        ("center","General"),("center","General"),("center","General"),
        ("left","General"),("center","General"),("center",MONEY),
        ("right",MONEY),("right",MONEY)]),
    "Data_Pembayaran": (4, 25, 26, 3, [
        ("center","General"),("center","General"),("center","General"),
        ("right",MONEY)]),
}
for name, (ncol, last_data, total_row, total_label_col, colspec) in sheets_spec.items():
    ws = wb[name]
    last_letter = openpyxl.utils.get_column_letter(ncol)
    style_title(ws, last_letter)
    style_header(ws, 2, ncol, height=30)
    for r in range(3, last_data + 1):
        ws.row_dimensions[r].height = 20
        alt = (r % 2 == 0)
        for idx, c in enumerate(ws[r], start=1):
            if idx > ncol: break
            halign, fmt = colspec[idx - 1]
            style_data_cell(c, idx == 1, idx == ncol, alt, halign, fmt)
    if total_row:
        ws.row_dimensions[total_row].height = 26
        for idx, c in enumerate(ws[total_row], start=1):
            if idx > ncol: break
            c.border = total_border(idx == 1, idx == ncol)
            c.alignment = Alignment(horizontal="right", vertical="center")
            c.font = F(11, bold=True)
            if idx == total_label_col:
                c.fill = fill(CREAM)
            elif idx == ncol:
                c.fill = fill(GREEN); c.number_format = MONEY
            else:
                c.fill = fill(CREAM)
            c.protection = Protection(locked=True)
    ws.auto_filter.ref = f"A2:{last_letter}{last_data}"
    ws.freeze_panes = "A3"
    ws.sheet_properties.tabColor = DARK
    protect(ws)
    print_setup(ws, f"A1:{last_letter}{total_row or last_data}")

# ---------- Jawaban_Pencocokan (lembar kerja) ----------
ws = wb["Jawaban_Pencocokan"]
if "A1:K1" in [str(r) for r in ws.merged_cells.ranges]:
    ws.unmerge_cells("A1:K1")
ws.merge_cells("A1:L1")
style_title(ws, "L")
style_header(ws, 2, 12, height=36)
jawab_spec = [("center","General"),("center","General"),("left","General"),
              ("right",MONEY)]
for r in list(range(3, 24)) + [25, 26]:
    ws.row_dimensions[r].height = 20
    alt = (r % 2 == 0)
    for idx, c in enumerate(ws[r], start=1):
        if idx > 12: break
        if idx <= 4:
            halign, fmt = jawab_spec[idx - 1]
            style_data_cell(c, idx == 1, False, alt, halign, fmt)
        else:
            # yellow answer cells: unlocked
            c.font = F(11, bold=(r == 3))
            c.fill = fill(YELLOW)
            if idx in (5, 6, 7):
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.number_format = "General"
            elif idx in (8, 9, 10):
                c.alignment = Alignment(horizontal="center", vertical="center")
                c.number_format = MONEY
            elif idx == 11:
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
                c.number_format = "General"
            else:
                c.alignment = Alignment(horizontal="right", vertical="center")
                c.number_format = MONEY
            c.border = data_border(False, idx == 12)
            c.protection = Protection(locked=False)
# row 24: section band for GR rows
ws.row_dimensions[24].height = 24
for idx, c in enumerate(ws[24], start=1):
    if idx > 12: break
    c.font = F(11, bold=True)
    c.fill = fill(GOLD if idx <= 4 else WHITE)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c.protection = Protection(locked=True)
# row 27 spacer, row 28 total
ws.row_dimensions[27].height = 12
ws.row_dimensions[28].height = 26
for idx, c in enumerate(ws[28], start=1):
    if idx > 12: break
    c.border = total_border(idx == 1, idx == 12)
    c.fill = fill(CREAM)
    c.font = F(11, bold=True)
    c.alignment = Alignment(horizontal="right", vertical="center")
    c.protection = Protection(locked=True)
ws["L28"].fill = fill(GREEN)
ws["L28"].number_format = MONEY
ws.auto_filter.ref = "A2:L23"
ws.freeze_panes = "A3"
ws.sheet_properties.tabColor = GOLD
dv = DataValidation(type=None, allowBlank=False, showDropDown=False,
                    showInputMessage=True, showErrorMessage=False)
dv.promptTitle = "Sel jawaban"
dv.prompt = ("Isi hasil pencocokan tiga arah untuk faktur ini: Ada PO?, "
             "Ada Penerimaan?, Harga Cocok?, Qty Diterima, Qty Faktur, "
             "Kali Dibayar, Jenis Temuan, dan Nilai Bermasalah (Rp). "
             "Baris INV-001 adalah contoh yang sudah terisi.")
dv.add("E4:L23"); dv.add("E25:L26")
ws.add_data_validation(dv)
protect(ws)
print_setup(ws, "A1:L28")

# ---------- Rekap_Supplier (otomatis) ----------
ws = wb["Rekap_Supplier"]
style_title(ws, "D", font_size=13)
ws.row_dimensions[1].height = 42
style_header(ws, 2, 4, height=38)
for r in range(3, 8):
    ws.row_dimensions[r].height = 20
    alt = (r % 2 == 0)
    for idx, c in enumerate(ws[r], start=1):
        if idx > 4: break
        if idx in (2, 3):
            c.font = F(11); c.fill = fill(GREEN)
            c.alignment = Alignment(horizontal="center" if idx == 2 else "right",
                                    vertical="center")
            c.number_format = MONEY
            c.border = data_border(False, False)
            c.protection = Protection(locked=True)
        else:
            style_data_cell(c, idx == 1, idx == 4, alt,
                            "left", "General")
ws.row_dimensions[8].height = 26
for idx, c in enumerate(ws[8], start=1):
    if idx > 4: break
    c.border = total_border(idx == 1, idx == 4)
    c.font = F(11, bold=True)
    if idx in (2, 3):
        c.fill = fill(GREEN); c.number_format = MONEY
        c.alignment = Alignment(horizontal="center" if idx == 2 else "right",
                                vertical="center")
    else:
        c.fill = fill(CREAM)
        c.alignment = Alignment(horizontal="left" if idx == 1 else "right",
                                vertical="center")
    c.protection = Protection(locked=True)
ws.row_dimensions[9].height = 12
ws.row_dimensions[10].height = 22
for idx, c in enumerate(ws[10], start=1):
    if idx > 4: break
    c.font = F(10, color=SAGE_TXT)
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    c.protection = Protection(locked=True)
ws.freeze_panes = "A3"
ws.sheet_properties.tabColor = SAGE
protect(ws)
print_setup(ws, "A1:D10")

# ---------- Instruksi (dibangun ulang, pola M-01) ----------
old = wb["Instruksi"]
wb.remove(old)
ws = wb.create_sheet("Instruksi", 0)
for col in "ABCDEF":
    ws.column_dimensions[col].width = 18.0

def merged_row(r, text, font, height, align_h="left", wrap=False, fill_hex=None):
    ws.merge_cells(f"A{r}:F{r}")
    ws.row_dimensions[r].height = height
    c = ws.cell(row=r, column=1, value=text)
    c.font = font
    c.alignment = Alignment(horizontal=align_h, vertical="center", wrap_text=wrap, indent=1 if align_h == "left" else 0)
    if fill_hex: c.fill = fill(fill_hex)
    return c

def heading(r, text):
    merged_row(r, text, F(12, bold=True), 24, align_h="left")
    for idx in range(1, 7):
        ws.cell(row=r, column=idx).border = Border(bottom=med_gold)

def body(r, text, height):
    merged_row(r, text, F(11), height, align_h="left", wrap=True)

merged_row(1, "X-01 — Investigasi Fraud Pengadaan: Pencocokan Tiga Arah",
           F(16, bold=True, color=CREAM), 34, fill_hex=DARK)
merged_row(2, "Contoh Tantangan  •  Tingkat Ekstra Sulit  •  Office Quest",
           F(10, color=DARK), 20, fill_hex=SAGE)
ws.row_dimensions[3].height = 10
meta = [
    ("Kode tantangan", "X-01"),
    ("Tingkat", "Ekstra Sulit"),
    ("Pemberi", "Pak Bima"),
    ("Jenis", "Studi Kasus — Audit Investigasi / Pengadaan"),
    ("Hadiah", "15.000 koin  (tanpa XP — XP hanya dari tugas harian)"),
    ("Syarat lulus", "Skor ≥ 90"),
    ("Perkiraan", "Paling berat di katalog; versi contoh diperkecil supaya polanya mudah diperiksa."),
]
thin_all = Border(left=thin_sage, right=thin_sage, top=thin_sage, bottom=thin_sage)
for i, (label, value) in enumerate(meta):
    r = 4 + i
    ws.row_dimensions[r].height = 22
    ws.merge_cells(f"A{r}:B{r}"); ws.merge_cells(f"C{r}:F{r}")
    lc = ws.cell(row=r, column=1, value=label)
    lc.font = F(11, bold=True); lc.fill = fill(CREAM)
    lc.alignment = Alignment(vertical="center")
    vc = ws.cell(row=r, column=3, value=value)
    vc.font = F(11); vc.fill = fill(WHITE)
    vc.alignment = Alignment(vertical="center")
    for idx in range(1, 7):
        ws.cell(row=r, column=idx).border = thin_all
ws.row_dimensions[11].height = 10

def h_for(text, per_line=105):
    lines = max(1, -(-len(text) // per_line))
    return 23 if lines == 1 else 19 * lines

r = 12
heading(r, "Cerita"); r += 1
t = "Perusahaan manufaktur mencurigai permainan di bagian pengadaan: ada faktur yang dibayar tanpa barangnya pernah diterima, dan ada pembayaran ganda untuk faktur yang sama. Kamu diminta membuktikannya dari data — bukan dari kecurigaan."
body(r, t, h_for(t)); r += 1
ws.row_dimensions[r].height = 8; r += 1
heading(r, "Yang dikerjakan — pencocokan tiga arah (three-way matching)"); r += 1
items = [
 "1. Untuk SETIAP faktur di sheet Data_Faktur, cocokkan tiga dokumen: Purchase Order (Data_PO), Bukti Penerimaan Barang (Data_Penerimaan), dan Faktur itu sendiri.",
 "2. Di sheet Jawaban_Pencocokan, isi kolom kuning untuk setiap faktur: Ada PO?, Ada Penerimaan?, Harga Cocok?, Qty Faktur vs Qty Diterima, dan Jumlah Pembayaran (cek di Data_Pembayaran).",
 "3. Tentukan Jenis Temuan — pilih satu yang paling berat bila ada beberapa:  Tanpa Penerimaan  |  Tanpa PO  |  Harga Berbeda dari PO  |  Qty Dibayar Melebihi Qty Diterima  |  Pembayaran Ganda  |  Sesuai — Tidak Ada Temuan.",
 "4. Isi Nilai Bermasalah (Rp): untuk harga berbeda = selisih harga × qty faktur; untuk qty berlebih = qty berlebih × harga PO; untuk tanpa penerimaan / pembayaran ganda = seluruh total faktur; untuk yang sesuai = 0.",
 "5. Sheet Rekap_Supplier TIDAK perlu diisi manual — total nilai bermasalah dan jumlah temuan per supplier terhitung otomatis dengan rumus SUMIF / COUNTIFS dari Jawaban_Pencocokan. Jangan menimpa kolom rumusnya.",
 "6. Baris pertama Jawaban_Pencocokan (INV-001) sudah diisi sebagai CONTOH yang sesuai / tidak ada temuan.",
]
for t in items:
    body(r, t, h_for(t)); r += 1
ws.row_dimensions[r].height = 8; r += 1
heading(r, "Aturan pencocokan"); r += 1
t = "• Harga cocok bila Harga Faktur = Harga PO untuk kode barang yang sama.  • Qty yang boleh dibayar maksimal = qty yang benar-benar diterima.  • Satu faktur hanya boleh dibayar SATU kali.  • Penerimaan tanpa PO dicatat di baris bawah Jawaban_Pencocokan (GR-021 dan GR-022)."
body(r, t, h_for(t)); r += 1
ws.row_dimensions[r].height = 8; r += 1
heading(r, "Rumus yang dipakai"); r += 1
for t in [
 "• Kolom Jumlah Temuan di sheet Rekap_Supplier memakai COUNTIFS — menghitung baris temuan (Nilai Bermasalah > 0) untuk tiap supplier dari sheet Jawaban_Pencocokan.",
 "• Kolom Total Nilai Bermasalah di sheet Rekap_Supplier memakai SUMIF — menjumlahkan Nilai Bermasalah (Rp) untuk tiap supplier.",
 "• TOTAL NILAI BERMASALAH di sheet Jawaban_Pencocokan memakai SUM — menjumlahkan seluruh kolom Nilai Bermasalah (L3:L26).",
 "Ingat: semua rumus di Rekap_Supplier terhitung otomatis — jangan menimpa kolom rumusnya.",
]:
    body(r, t, h_for(t)); r += 1
ws.row_dimensions[r].height = 8; r += 1
heading(r, "Cek silang — periksa hasilmu sendiri"); r += 1
for t in [
 "1. Total Nilai Bermasalah di sheet Rekap_Supplier (TOTAL SEMUA SUPPLIER) harus sama dengan TOTAL NILAI BERMASALAH di sheet Jawaban_Pencocokan.",
 "2. Pastikan setiap faktur di Jawaban_Pencocokan sudah terisi kolom kuningnya (21 faktur, baris 3–23) dan dua baris penerimaan tanpa PO (GR-021 dan GR-022) juga sudah dicatat.",
 "3. Baris INV-001 adalah contoh yang sudah terisi — bandingkan pola pengisianmu dengan baris itu.",
 "4. Simpan file ini (Ctrl+S), lalu unggah kembali hasilnya untuk diperiksa. Skor ≥ 90 = lulus, hadiah 15.000 koin diberikan sekali.",
]:
    body(r, t, h_for(t)); r += 1
ws.row_dimensions[r].height = 8; r += 1
heading(r, "Daftar sheet"); r += 1
t = "Data_PO  •  Data_Penerimaan  •  Data_Faktur  •  Data_Pembayaran  •  Jawaban_Pencocokan (lembar kerjamu)  •  Rekap_Supplier (otomatis)"
body(r, t, h_for(t)); r += 1
ws.row_dimensions[r].height = 8; r += 1
heading(r, "Catatan versi contoh"); r += 1
t = "Versi contoh untuk dicek ini memakai 20 PO, 20 penerimaan, 21 faktur, dan 23 pembayaran supaya polanya mudah diperiksa. Versi final tantangan sesuai katalog memakai sekitar 300 transaksi dengan pola temuan yang sama. Di dalam data contoh ini memang sengaja ditanam temuan: faktur tanpa penerimaan, harga faktur di atas harga PO, qty ditagih melebihi qty diterima, penerimaan tanpa PO, dan pembayaran ganda."
body(r, t, h_for(t)); r += 1
ws.row_dimensions[r].height = 8; r += 1
# legend row: yellow swatch + text
ws.merge_cells(f"B{r}:F{r}")
ws.row_dimensions[r].height = 28
sw = ws.cell(row=r, column=1); sw.fill = fill(YELLOW)
lg = ws.cell(row=r, column=2,
    value="Sel kuning = sel jawaban (diisi pemain). Sel hijau = rumus otomatis. Sel lain terkunci supaya data tidak berubah tanpa sengaja.")
lg.font = F(11, bold=True)
lg.alignment = Alignment(vertical="center", wrap_text=True)
r += 1
merged_row(r, "Sheet dilindungi tanpa kata sandi. Jangan mengubah data sumber. Bila terpaksa membuka proteksi: tab Review/Tinjau → Unprotect Sheet/Buka Proteksi Lembar.",
           F(9, color=SAGE_TXT), 35, wrap=True)
last_row = r
ws.freeze_panes = "A3"
ws.sheet_properties.tabColor = GOLD
protect(ws)
print_setup(ws, f"A1:F{last_row}", titles="$1:$2", fit_h=0)

wb.active = 0
wb.save(OUT)
print("saved", OUT, "instruksi rows:", last_row)
