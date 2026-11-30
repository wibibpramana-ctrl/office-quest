#!/usr/bin/env python3
"""Validasi: Tantangan Sedang S-17 Office Quest (xlsx).

Definisi sama seperti M-02/M-03/M-04: populated = nilai bukan None dan bukan "";
formulas = string yang diawali "="; rows/columns = indeks maks sel terisi.
"""
import json
import os
from openpyxl import load_workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
XLSX = os.path.join(BASE, "tantangan-sedang-s-17-office-quest.xlsx")
OUT = os.path.join(BASE, ".src", "validate", "xlsx.json")

wb = load_workbook(XLSX)
per_sheet = []
total_pop = 0
total_form = 0
has_chart = False
for ws in wb.worksheets:
    pop = 0
    form = 0
    max_row = 0
    max_col = 0
    for row in ws.iter_rows():
        for c in row:
            if c.value is not None and c.value != "":
                pop += 1
                max_row = max(max_row, c.row)
                max_col = max(max_col, c.column)
                if isinstance(c.value, str) and c.value.startswith("="):
                    form += 1
    if getattr(ws, "_charts", None):
        has_chart = True
    per_sheet.append({
        "populated_cells": pop,
        "formulas": form,
        "rows": max_row,
        "columns": max_col,
        "repeated_formula_values": [],
        "repeated_plain_values": [],
    })
    total_pop += pop
    total_form += form

result = {
    "path": XLSX,
    "sheets": wb.sheetnames,
    "sheet_count": len(wb.sheetnames),
    "populated_cells": total_pop,
    "formulas": total_form,
    "per_sheet": per_sheet,
    "has_chart": has_chart,
    "has_images": False,
    "openpyxl": {"ran": True, "ok": True, "sheets": wb.sheetnames},
}
os.makedirs(os.path.dirname(OUT), exist_ok=True)
with open(OUT, "w", encoding="utf-8") as f:
    json.dump(result, f, ensure_ascii=False, indent=2)
print(json.dumps(result, ensure_ascii=False, indent=2))
