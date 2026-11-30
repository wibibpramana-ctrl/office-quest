#!/usr/bin/env python3
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from pathlib import Path

OUT = Path(__file__).resolve().parent.parent / "contoh-tantangan-ekstra-sulit-x-01-office-quest.xlsx"

GREEN = "2F5233"; GOLD = "D9A441"; CREAM = "FFF8E7"; SAGE = "DCE8C8"
YELLOW = "FFF3B0"; LIGHT = "F7F1DE"; GREY = "EDEDED"; RED = "FCE8E8"
thin = Side(style="thin", color="B0B0B0")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
hdr_font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
hdr_fill = PatternFill("solid", fgColor=GREEN)
title_font = Font(name="Calibri", bold=True, color=GREEN, size=16)
sub_font = Font(name="Calibri", bold=True, color="333333", size=11)
body = Font(name="Calibri", size=11)
bold = Font(name="Calibri", size=11, bold=True)
money = '#,##0'
yellow_fill = PatternFill("solid", fgColor=YELLOW)
cream_fill = PatternFill("solid", fgColor=CREAM)

wb = openpyxl.Workbook()
wb.properties.title = "Contoh Tantangan Ekstra Sulit X-01 Office Quest"
wb.properties.creator = "Office Quest"

def style_header(ws, row, cols):
    for c in range(1, cols+1):
        cell = ws.cell(row=row, column=c)
        cell.font = hdr_font; cell.fill = hdr_fill; cell.border = border
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

def finish(ws, widths, freeze=None):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    if freeze: ws.freeze_panes = freeze
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.page_setup.orientation = "landscape"
    ws.print_options.horizontalCentered = True

# ---------- Instruksi ----------
ws = wb.active; ws.title = "Instruksi"
ws.sheet_properties.pageSetUpPr.fitToPage = True
lines = [
    ("title", "X-01 — Investigasi Fraud Pengadaan: Pencocokan Tiga Arah"),
    ("", ""),
    ("bold", "Tingkat: Ekstra Sulit  •  Pemberi: Pak Bima  •  Hadiah: 15.000 koin  •  Syarat lulus: Skor ≥ 90"),
    ("bold", "Jenis: Studi Kasus — Audit Investigasi / Pengadaan"),
    ("", ""),
    ("sub", "Cerita"),
    ("", "Perusahaan manufaktur mencurigai permainan di bagian pengadaan: ada faktur yang dibayar tanpa barangnya pernah diterima, dan ada pembayaran ganda untuk faktur yang sama. Kamu diminta membuktikannya dari data — bukan dari kecurigaan."),
    ("", ""),
    ("sub", "Yang dikerjakan — pencocokan tiga arah (three-way matching)"),
    ("", "1. Untuk SETIAP faktur di sheet Data_Faktur, cocokkan tiga dokumen: Purchase Order (Data_PO), Bukti Penerimaan Barang (Data_Penerimaan), dan Faktur itu sendiri."),
    ("", "2. Di sheet Jawaban_Pencocokan, isi kolom kuning untuk setiap faktur: Ada PO?, Ada Penerimaan?, Harga Cocok?, Qty Faktur vs Qty Diterima, dan Jumlah Pembayaran (cek di Data_Pembayaran)."),
    ("", "3. Tentukan Jenis Temuan — pilih satu yang paling berat bila ada beberapa:  Tanpa Penerimaan  |  Tanpa PO  |  Harga Berbeda dari PO  |  Qty Dibayar Melebihi Qty Diterima  |  Pembayaran Ganda  |  Sesuai — Tidak Ada Temuan."),
    ("", "4. Isi Nilai Bermasalah (Rp): untuk harga berbeda = selisih harga × qty faktur; untuk qty berlebih = qty berlebih × harga PO; untuk tanpa penerimaan / pembayaran ganda = seluruh total faktur; untuk yang sesuai = 0."),
    ("", "5. Sheet Rekap_Supplier TIDAK perlu diisi manual — total nilai bermasalah dan jumlah temuan per supplier terhitung otomatis dengan rumus SUMIF / COUNTIFS dari Jawaban_Pencocokan. Jangan menimpa kolom rumusnya."),
    ("", "6. Baris pertama Jawaban_Pencocokan (INV-001) sudah diisi sebagai CONTOH yang sesuai / tidak ada temuan."),
    ("", ""),
    ("sub", "Aturan pencocokan"),
    ("", "• Harga cocok bila Harga Faktur = Harga PO untuk kode barang yang sama.  • Qty yang boleh dibayar maksimal = qty yang benar-benar diterima.  • Satu faktur hanya boleh dibayar SATU kali.  • Penerimaan tanpa PO dicatat di baris bawah Jawaban_Pencocokan (GR-021 dan GR-022)."),
    ("", ""),
    ("sub", "Legenda"),
    ("", "Sel KUNING = kolom yang kamu isi.   Sel PUTIH / abu = data sumber, jangan diubah.   Sel HIJAU di Rekap = rumus otomatis."),
    ("", ""),
    ("sub", "Daftar sheet"),
    ("", "Data_PO  •  Data_Penerimaan  •  Data_Faktur  •  Data_Pembayaran  •  Jawaban_Pencocokan (lembar kerjamu)  •  Rekap_Supplier (otomatis)"),
    ("", ""),
    ("sub", "Catatan versi contoh"),
    ("", "Versi contoh untuk dicek ini memakai 20 PO, 20 penerimaan, 21 faktur, dan 23 pembayaran supaya polanya mudah diperiksa. Versi final tantangan sesuai katalog memakai sekitar 300 transaksi dengan pola temuan yang sama. Di dalam data contoh ini memang sengaja ditanam temuan: faktur tanpa penerimaan, harga faktur di atas harga PO, qty ditagih melebihi qty diterima, penerimaan tanpa PO, dan pembayaran ganda."),
]
r = 1
for kind, text in lines:
    c = ws.cell(row=r, column=1, value=text)
    c.alignment = Alignment(wrap_text=True, vertical="center")
    if kind == "title": c.font = title_font; ws.row_dimensions[r].height = 28
    elif kind == "sub": c.font = Font(name="Calibri", bold=True, color=GREEN, size=12)
    elif kind == "bold": c.font = bold
    else: c.font = body; ws.row_dimensions[r].height = 30 if len(text) > 110 else 16
    r += 1
ws.merge_cells("A1:H1")
for row in range(2, r):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
ws.column_dimensions["A"].width = 22
for col in "BCDEFGH": ws.column_dimensions[col].width = 16
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.page_setup.orientation = "portrait"; ws.page_setup.fitToWidth = 1

# ---------- Data ----------
def data_sheet(name, headers, rows, widths, money_cols=(), qty_note=None):
    s = wb.create_sheet(name)
    s.cell(row=1, column=1, value=name.replace("_", " ")).font = Font(name="Calibri", bold=True, color=GREEN, size=13)
    for i, h in enumerate(headers, 1): s.cell(row=2, column=i, value=h)
    style_header(s, 2, len(headers))
    for ri, row in enumerate(rows, 3):
        for ci, v in enumerate(row, 1):
            cell = s.cell(row=ri, column=ci, value=v); cell.font = body; cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if ci in money_cols: cell.number_format = money
            if ri % 2 == 0: cell.fill = cream_fill
    # total formula row where money total col exists
    finish(s, widths, freeze="A3")
    return s

PO = [
    ("PO-001","2026-10-02","PT Baja Nusantara","BJ-01","Plat Baja 5mm",100,50000),
    ("PO-002","2026-10-03","CV Sinar Elektronik","EL-01","Motor Listrik 3 Phase",20,850000),
    ("PO-003","2026-10-05","PT Sumber Kimia","KM-01","Resin Kimia (kg)",500,32000),
    ("PO-004","2026-10-06","CV Plastik Jaya","PL-01","Biji Plastik (kg)",1000,18000),
    ("PO-005","2026-10-07","PT Mesin Presisi","MS-01","Bearing 6204",200,75000),
    ("PO-006","2026-10-08","PT Baja Nusantara","BJ-02","Pipa Baja 2 inch",150,62000),
    ("PO-007","2026-10-09","CV Sinar Elektronik","EL-02","Kabel Roll 100m",50,210000),
    ("PO-008","2026-10-10","PT Sumber Kimia","KM-02","Pelarut Industri (liter)",300,45000),
    ("PO-009","2026-10-12","CV Plastik Jaya","PL-02","Kemasan Box",2000,3500),
    ("PO-010","2026-10-13","PT Mesin Presisi","MS-02","Gear Set",40,420000),
    ("PO-011","2026-10-14","PT Baja Nusantara","BJ-01","Plat Baja 5mm",80,50000),
    ("PO-012","2026-10-15","CV Sinar Elektronik","EL-03","Panel Kontrol",10,2500000),
    ("PO-013","2026-10-16","PT Sumber Kimia","KM-03","Katalis (kg)",100,150000),
    ("PO-014","2026-10-17","CV Plastik Jaya","PL-03","Film Plastik (roll)",800,12000),
    ("PO-015","2026-10-19","PT Mesin Presisi","MS-03","Sensor Proximity",60,380000),
    ("PO-016","2026-10-20","PT Baja Nusantara","BJ-03","Baut Set (pak)",5000,2000),
    ("PO-017","2026-10-21","CV Sinar Elektronik","EL-04","Trafo 50 kVA",5,4800000),
    ("PO-018","2026-10-22","PT Sumber Kimia","KM-01","Resin Kimia (kg)",400,32000),
    ("PO-019","2026-10-23","CV Plastik Jaya","PL-01","Biji Plastik (kg)",1200,18000),
    ("PO-020","2026-10-24","PT Mesin Presisi","MS-04","Motor Servo",15,1950000),
]
po_rows = [p + (p[5]*p[6],) for p in PO]
s = data_sheet("Data_PO", ["No PO","Tanggal PO","Supplier","Kode Barang","Nama Barang","Qty PO","Harga PO (Rp)","Total PO (Rp)"], po_rows, [12,13,22,11,24,10,16,17], money_cols=(7,8))
last = 2+len(po_rows)
s.cell(row=last+1, column=7, value="TOTAL").font = bold
c = s.cell(row=last+1, column=8, value=f"=SUM(H3:H{last})"); c.font = bold; c.number_format = money; c.border = border

GR = [
    ("GR-001","PO-001","2026-10-04","PT Baja Nusantara","BJ-01",100,"Baik"),
    ("GR-002","PO-002","2026-10-05","CV Sinar Elektronik","EL-01",20,"Baik"),
    ("GR-003","PO-003","2026-10-07","PT Sumber Kimia","KM-01",500,"Baik"),
    ("GR-004","PO-004","2026-10-08","CV Plastik Jaya","PL-01",1000,"Baik"),
    ("GR-005","PO-005","2026-10-09","PT Mesin Presisi","MS-01",200,"Baik"),
    ("GR-006","PO-006","2026-10-10","PT Baja Nusantara","BJ-02",120,"Sebagian — 30 belum dikirim"),
    ("GR-007","PO-007","2026-10-11","CV Sinar Elektronik","EL-02",50,"Baik"),
    ("GR-008","PO-008","2026-10-12","PT Sumber Kimia","KM-02",300,"Baik"),
    ("GR-009","PO-009","2026-10-14","CV Plastik Jaya","PL-02",2000,"Baik"),
    ("GR-010","PO-010","2026-10-15","PT Mesin Presisi","MS-02",40,"Baik"),
    ("GR-011","PO-011","2026-10-16","PT Baja Nusantara","BJ-01",80,"Baik"),
    ("GR-012","PO-013","2026-10-18","PT Sumber Kimia","KM-03",100,"Baik"),
    ("GR-013","PO-014","2026-10-19","CV Plastik Jaya","PL-03",800,"Baik"),
    ("GR-014","PO-015","2026-10-21","PT Mesin Presisi","MS-03",50,"Sebagian — 10 belum dikirim"),
    ("GR-015","PO-016","2026-10-22","PT Baja Nusantara","BJ-03",5000,"Baik"),
    ("GR-016","PO-018","2026-10-24","PT Sumber Kimia","KM-01",400,"Baik"),
    ("GR-017","PO-019","2026-10-25","CV Plastik Jaya","PL-01",1200,"Baik"),
    ("GR-018","PO-020","2026-10-26","PT Mesin Presisi","MS-04",15,"Baik"),
    ("GR-021","— (tanpa PO)","2026-10-27","PT Baja Nusantara","BJ-02",45,"Diterima gudang, PO tidak ditemukan"),
    ("GR-022","— (tanpa PO)","2026-10-28","CV Sinar Elektronik","EL-02",12,"Diterima gudang, PO tidak ditemukan"),
]
data_sheet("Data_Penerimaan", ["No Penerimaan","No PO","Tanggal Terima","Supplier","Kode Barang","Qty Diterima","Keterangan"], GR, [15,15,14,22,11,13,36])

INV = [
    ("INV-001","PO-001","2026-10-05","PT Baja Nusantara","BJ-01",100,50000),
    ("INV-002","PO-002","2026-10-06","CV Sinar Elektronik","EL-01",20,850000),
    ("INV-003","PO-003","2026-10-08","PT Sumber Kimia","KM-01",500,38000),
    ("INV-004","PO-004","2026-10-09","CV Plastik Jaya","PL-01",1000,18000),
    ("INV-005","PO-005","2026-10-10","PT Mesin Presisi","MS-01",200,75000),
    ("INV-006","PO-006","2026-10-11","PT Baja Nusantara","BJ-02",150,62000),
    ("INV-007","PO-007","2026-10-12","CV Sinar Elektronik","EL-02",50,210000),
    ("INV-008","PO-008","2026-10-13","PT Sumber Kimia","KM-02",300,52000),
    ("INV-009","PO-009","2026-10-15","CV Plastik Jaya","PL-02",2000,3500),
    ("INV-010","PO-010","2026-10-16","PT Mesin Presisi","MS-02",40,465000),
    ("INV-011","PO-011","2026-10-17","PT Baja Nusantara","BJ-01",80,50000),
    ("INV-012","PO-012","2026-10-18","CV Sinar Elektronik","EL-03",10,2500000),
    ("INV-013","PO-013","2026-10-19","PT Sumber Kimia","KM-03",100,150000),
    ("INV-014","PO-014","2026-10-20","CV Plastik Jaya","PL-03",800,12000),
    ("INV-015","PO-015","2026-10-22","PT Mesin Presisi","MS-03",60,380000),
    ("INV-016","PO-016","2026-10-23","PT Baja Nusantara","BJ-03",5000,2000),
    ("INV-017","PO-017","2026-10-24","CV Sinar Elektronik","EL-04",5,4800000),
    ("INV-018","PO-018","2026-10-25","PT Sumber Kimia","KM-01",400,32000),
    ("INV-019","PO-019","2026-10-26","CV Plastik Jaya","PL-01",1200,21000),
    ("INV-020","PO-020","2026-10-27","PT Mesin Presisi","MS-04",15,1950000),
    ("INV-005B","PO-005","2026-10-28","PT Mesin Presisi","MS-01",200,75000),
]
inv_rows = [p + (p[5]*p[6],) for p in INV]
s = data_sheet("Data_Faktur", ["No Faktur","No PO","Tanggal Faktur","Supplier","Kode Barang","Qty Faktur","Harga Faktur (Rp)","Total Faktur (Rp)"], inv_rows, [13,10,14,22,11,11,17,17], money_cols=(7,8))
last = 2+len(inv_rows)
s.cell(row=last+1, column=7, value="TOTAL").font = bold
c = s.cell(row=last+1, column=8, value=f"=SUM(H3:H{last})"); c.font = bold; c.number_format = money; c.border = border

PAY = []
pay_no = 1
def pay(inv, amt, date):
    global pay_no
    PAY.append((f"PAY-{pay_no:03d}", inv, date, amt)); pay_no += 1
for inv in INV:
    pay(inv[0], inv[5]*inv[6], "2026-11-05")
# double payments
pay("INV-002", 20*850000, "2026-11-12")
pay("INV-011", 80*50000, "2026-11-13")
# INV-005B is the duplicate invoice for PO-005, paid once (listed above in loop) — that itself is the duplicate billing
s = data_sheet("Data_Pembayaran", ["No Pembayaran","No Faktur","Tanggal Bayar","Jumlah Bayar (Rp)"], PAY, [16,14,15,19], money_cols=(4,))
last = 2+len(PAY)
s.cell(row=last+1, column=3, value="TOTAL").font = bold
c = s.cell(row=last+1, column=4, value=f"=SUM(D3:D{last})"); c.font = bold; c.number_format = money; c.border = border

# ---------- Jawaban ----------
s = wb.create_sheet("Jawaban_Pencocokan")
s.cell(row=1, column=1, value="LEMBAR KERJA — Isi HANYA kolom kuning. Baris INV-001 sudah diisi sebagai contoh.").font = Font(name="Calibri", bold=True, color=GREEN, size=12)
s.merge_cells("A1:K1")
headers = ["No Faktur","No PO","Supplier","Total Faktur (Rp)","Ada PO? (Ya/Tidak)","Ada Penerimaan? (Ya/Tidak)","Harga Faktur = Harga PO? (Ya/Tidak)","Qty Diterima","Qty Faktur","Jumlah Kali Dibayar","Jenis Temuan","Nilai Bermasalah (Rp)"]
# actually 12 cols A-L
headers = ["No Faktur","No PO","Supplier","Total Faktur (Rp)","Ada PO?","Ada Penerimaan?","Harga Cocok?","Qty Diterima","Qty Faktur","Kali Dibayar","Jenis Temuan","Nilai Bermasalah (Rp)"]
for i, h in enumerate(headers, 1): s.cell(row=2, column=i, value=h)
style_header(s, 2, len(headers))
for ri, inv in enumerate(INV, 3):
    vals = [inv[0], inv[1], inv[3], inv[5]*inv[6]]
    for ci, v in enumerate(vals, 1):
        cell = s.cell(row=ri, column=ci, value=v); cell.font = body; cell.border = border
        if ci == 4: cell.number_format = money
    for ci in range(5, 13):
        cell = s.cell(row=ri, column=ci); cell.font = body; cell.border = border; cell.fill = yellow_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if ci == 12: cell.number_format = money; cell.alignment = Alignment(horizontal="right")
        if ci == 11: cell.alignment = Alignment(wrap_text=True, vertical="center")
# example row INV-001
example = {5:"Ya",6:"Ya",7:"Ya",8:100,9:100,10:1,11:"Sesuai — Tidak Ada Temuan",12:0}
for ci, v in example.items():
    s.cell(row=3, column=ci, value=v)
# extra rows for GR without PO
r = 3+len(INV)
s.cell(row=r, column=1, value="Temuan penerimaan tanpa PO (isi bila ditemukan):").font = bold; s.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
for extra in ["GR-021","GR-022"]:
    r += 1
    s.cell(row=r, column=1, value=extra).font = body
    for ci in range(1, 13):
        c_ = s.cell(row=r, column=ci); c_.border = border
        if ci >= 5: c_.fill = yellow_fill
    s.cell(row=r, column=11, value="").font = body
total_row = r+2
s.cell(row=total_row, column=11, value="TOTAL NILAI BERMASALAH").font = bold
c = s.cell(row=total_row, column=12, value=f"=SUM(L3:L{r})"); c.font = bold; c.number_format = money; c.border = border; c.fill = PatternFill("solid", fgColor=SAGE)
finish(s, [13,10,22,17,10,14,11,11,11,11,30,19], freeze="A3")
JAW_LAST = r  # last data row incl extra GR rows
TOTAL_ROW = total_row

# ---------- Rekap ----------
s = wb.create_sheet("Rekap_Supplier")
s.cell(row=1, column=1, value="REKAP PER SUPPLIER — terhitung OTOMATIS dari Jawaban_Pencocokan (jangan ketik manual di kolom B dan C)").font = Font(name="Calibri", bold=True, color=GREEN, size=12)
s.merge_cells("A1:D1")
for i, h in enumerate(["Supplier","Jumlah Temuan (Nilai Bermasalah > 0)","Total Nilai Bermasalah (Rp)","Catatan"], 1): s.cell(row=2, column=i, value=h)
style_header(s, 2, 4)
suppliers = ["PT Baja Nusantara","CV Sinar Elektronik","PT Sumber Kimia","CV Plastik Jaya","PT Mesin Presisi"]
for ri, sup in enumerate(suppliers, 3):
    s.cell(row=ri, column=1, value=sup).font = body
    for ci in range(1, 5):
        cell = s.cell(row=ri, column=ci); cell.border = border
        if ci in (2,3): cell.fill = PatternFill("solid", fgColor=SAGE)
    s.cell(row=ri, column=2, value=f'=COUNTIFS(Jawaban_Pencocokan!$C$3:$C${JAW_LAST},$A{ri},Jawaban_Pencocokan!$L$3:$L${JAW_LAST},">0")')
    c = s.cell(row=ri, column=3, value=f'=SUMIF(Jawaban_Pencocokan!$C$3:$C${JAW_LAST},$A{ri},Jawaban_Pencocokan!$L$3:$L${JAW_LAST})')
    c.number_format = money
    s.cell(row=ri, column=4, value="").font = body
tr = 3+len(suppliers)
s.cell(row=tr, column=1, value="TOTAL SEMUA SUPPLIER").font = bold
for ci in (2,3):
    col = get_column_letter(ci)
    c = s.cell(row=tr, column=ci, value=f"=SUM({col}3:{col}{tr-1})"); c.font = bold; c.border = border
    if ci == 3: c.number_format = money
s.cell(row=tr+2, column=1, value="Cek silang: total ini harus sama dengan TOTAL NILAI BERMASALAH di sheet Jawaban_Pencocokan.").font = body
s.merge_cells(start_row=tr+2, start_column=1, end_row=tr+2, end_column=4)
finish(s, [24,34,24,30], freeze="A3")

wb.active = wb["Instruksi"]
wb.save(OUT)
print("saved", OUT)
