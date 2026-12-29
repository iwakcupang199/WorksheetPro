
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import CellIsRule, FormulaRule

OUTPUT = Path("WorksheetPro_All_in_One.xlsx")

wb = Workbook()
dashboard = wb.active
dashboard.title = "Dashboard"
guide = wb.create_sheet("Petunjuk")
tx = wb.create_sheet("Transaksi")
products = wb.create_sheet("Produk")
profit = wb.create_sheet("Laba Rugi")
analysis = wb.create_sheet("Analisis")

# ---------- STYLE ----------
navy = "17365D"
blue = "D9EAF7"
green = "E2F0D9"
red = "FCE4D6"
white = "FFFFFF"
grey = "F2F2F2"

def title(ws, text, end_col=6):
    ws.merge_cells(start_row=1, start_column=1,
                   end_row=1, end_column=end_col)
    c = ws.cell(1, 1, text)
    c.font = Font(size=16, bold=True, color=white)
    c.fill = PatternFill("solid", fgColor=navy)
    c.alignment = Alignment(horizontal="center")

def headers(ws, row, values):
    for col, value in enumerate(values, 1):
        c = ws.cell(row, col, value)
        c.font = Font(bold=True, color=white)
        c.fill = PatternFill("solid", fgColor=navy)
        c.alignment = Alignment(horizontal="center", wrap_text=True)

def widths(ws, mapping):
    for col, width in mapping.items():
        ws.column_dimensions[col].width = width

def add_table(ws, name, ref):
    tab = Table(displayName=name, ref=ref)
    tab.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False,
        showLastColumn=False,
        showRowStripes=True,
        showColumnStripes=False
    )
    ws.add_table(tab)

# ---------- TRANSAKSI ----------
title(tx, "SPREADSHEET TRANSAKSI", 4)
headers(tx, 3, ["Tanggal", "Deskripsi", "Kategori", "Jumlah (Rp)"])

sample_transactions = [
    ["2026-12-01", "Penjualan harian", "Pemasukan", 12500000],
    ["2026-12-03", "Penjualan online", "Pemasukan", 8200000],
    ["2026-12-05", "Pembelian bahan baku", "Pengeluaran", 6500000],
    ["2026-12-08", "Biaya operasional", "Pengeluaran", 2750000],
]

for row in sample_transactions:
    tx.append(row)

for r in range(4, 204):
    tx.cell(r, 1).number_format = "dd/mm/yyyy"
    tx.cell(r, 4).number_format = '"Rp" #,##0'

add_table(tx, "TabelTransaksi", "A3:D7")
widths(tx, {"A": 17, "B": 30, "C": 20, "D": 20})
tx.freeze_panes = "A4"
tx.auto_filter.ref = "A3:D203"

# ---------- PRODUK ----------
title(products, "DATA PRODUK DAN PERSEDIAAN", 7)
headers(products, 3, [
    "Nama Produk", "SKU", "Kategori", "Modal per Unit",
    "Harga Jual", "Stok Saat Ini", "Batas Minimum Stok"
])

sample_products = [
    ["Kopi Susu Gula Aren 250ml", "KOP-001", "Minuman", 8000, 15000, 24, 5],
    ["Es Teh Lemon 500ml", "TEH-001", "Minuman", 4000, 9000, 18, 5],
    ["Brownies Cokelat", "BRW-001", "Makanan", 12000, 22000, 3, 5],
    ["Roti Cokelat", "ROT-001", "Makanan", 5000, 10000, 0, 4],
    ["Keripik Pisang 100gr", "KRP-001", "Camilan", 7000, 12000, 15, 5],
    ["Cookies Matcha", "CKS-001", "Camilan", 9000, 16000, 2, 5],
    ["Air Mineral 600ml", "AM-001", "Minuman", 2500, 5000, 36, 10],
    ["Paket Snack Hemat", "SNK-001", "Paket", 15000, 25000, 8, 3],
]

for row in sample_products:
    products.append(row)

for r in range(4, 204):
    for col in (4, 5):
        products.cell(r, col).number_format = '"Rp" #,##0'
    products.cell(r, 6).number_format = '#,##0'
    products.cell(r, 7).number_format = '#,##0'

add_table(products, "TabelProduk", "A3:G11")
widths(products, {
    "A": 30, "B": 14, "C": 17, "D": 19,
    "E": 19, "F": 17, "G": 22
})
products.freeze_panes = "A4"

# Warna stok menipis dan habis
products.conditional_formatting.add(
    "F4:F203",
    CellIsRule(operator="equal", formula=["0"],
               fill=PatternFill("solid", fgColor="F4CCCC"))
)
products.conditional_formatting.add(
    "F4:F203",
    FormulaRule(formula=["AND(F4>0,F4<=G4)"],
                fill=PatternFill("solid", fgColor="FFF2CC"))
)

# ---------- LABA RUGI ----------
title(profit, "LAPORAN LABA RUGI", 3)
headers(profit, 3, ["Keterangan", "Nilai (Rp)", "Penjelasan"])

profit_data = [
    ["Total Pemasukan", '=SUMIF(Transaksi!C4:C203,"Pemasukan",Transaksi!D4:D203)',
     "Akumulasi seluruh transaksi pemasukan."],
    ["Total Pengeluaran", '=SUMIF(Transaksi!C4:C203,"Pengeluaran",Transaksi!D4:D203)',
     "Akumulasi seluruh transaksi pengeluaran."],
    ["Laba / Rugi Bersih", "=B4-B5",
     "Pemasukan dikurangi pengeluaran."],
    ["Total Modal Persediaan", "=SUMPRODUCT(Produk!D4:D203,Produk!F4:F203)",
     "Nilai modal seluruh stok yang tersedia."],
    ["Nilai Potensi Penjualan Stok", "=SUMPRODUCT(Produk!E4:E203,Produk!F4:F203)",
     "Estimasi nilai penjualan jika seluruh stok terjual."],
    ["Produk Stok Menipis", "=SUMPRODUCT((Produk!F4:F203>0)*(Produk!F4:F203<=Produk!G4:G203))",
     "Produk yang stoknya mencapai batas minimum."],
    ["Produk Stok Habis", '=COUNTIF(Produk!F4:F203,0)',
     "Produk dengan stok nol."],
]

for row in profit_data:
    profit.append(row)

for r in range(4, 11):
    profit.cell(r, 2).number_format = '"Rp" #,##0'

widths(profit, {"A": 31, "B": 24, "C": 62})

# ---------- DASHBOARD ----------
title(dashboard, "WORKSHEETPRO - DASHBOARD USAHA", 8)

dashboard["A3"] = "Total Pemasukan"
dashboard["B3"] = "='Laba Rugi'!B4"
dashboard["D3"] = "Total Pengeluaran"
dashboard["E3"] = "='Laba Rugi'!B5"
dashboard["G3"] = "Laba / Rugi"
dashboard["H3"] = "='Laba Rugi'!B6"

dashboard["A5"] = "Jumlah Produk"
dashboard["B5"] = "=COUNTA(Produk!A4:A203)"
dashboard["D5"] = "Total Unit Stok"
dashboard["E5"] = "=SUM(Produk!F4:F203)"
dashboard["G5"] = "Stok Habis"
dashboard["H5"] = "='Laba Rugi'!B10"

for cell in ["A3", "D3", "G3", "A5", "D5", "G5"]:
    dashboard[cell].font = Font(bold=True, color=white)
    dashboard[cell].fill = PatternFill("solid", fgColor=navy)

for cell in ["B3", "E3", "H3", "B5", "E5", "H5"]:
    dashboard[cell].font = Font(bold=True, size=13)
    dashboard[cell].fill = PatternFill("solid", fgColor=blue)

for cell in ["B3", "E3", "H3"]:
    dashboard[cell].number_format = '"Rp" #,##0'

# Data bantu diagram
dashboard["A9"] = "Kategori"
dashboard["B9"] = "Jumlah"
dashboard["A10"] = "Pemasukan"
dashboard["B10"] = "='Laba Rugi'!B4"
dashboard["A11"] = "Pengeluaran"
dashboard["B11"] = "='Laba Rugi'!B5"

bar = BarChart()
bar.type = "col"
bar.style = 10
bar.title = "Perbandingan Pemasukan dan Pengeluaran"
bar.y_axis.title = "Rupiah"
bar.x_axis.title = "Kategori"
bar.add_data(Reference(dashboard, min_col=2, min_row=9, max_row=11),
             titles_from_data=True)
bar.set_categories(Reference(dashboard, min_col=1, min_row=10, max_row=11))
bar.height = 8
bar.width = 16
dashboard.add_chart(bar, "A14")

# Grafik stok per produk
stock_chart = BarChart()
stock_chart.type = "bar"
stock_chart.style = 11
stock_chart.title = "Jumlah Stok per Produk"
stock_chart.x_axis.title = "Unit"
stock_chart.y_axis.title = "Produk"
stock_chart.add_data(Reference(products, min_col=6, min_row=3, max_row=11),
                     titles_from_data=True)
stock_chart.set_categories(Reference(products, min_col=1, min_row=4, max_row=11))
stock_chart.height = 9
stock_chart.width = 16
dashboard.add_chart(stock_chart, "I14")

widths(dashboard, {
    "A": 22, "B": 20, "C": 4, "D": 22,
    "E": 20, "F": 4, "G": 20, "H": 20,
    "I": 20
})
dashboard.freeze_panes = "A3"

# ---------- ANALISIS ----------
title(analysis, "PENJELASAN DAN ANALISIS USAHA", 3)
headers(analysis, 3, ["Indikator", "Cara Membaca", "Penjelasan"])

analysis_rows = [
    ["Pemasukan vs Pengeluaran",
     "Bandingkan kedua batang pada Dashboard.",
     "Jika pemasukan lebih tinggi, transaksi menghasilkan surplus sebelum memperhitungkan faktor lain."],
    ["Laba / Rugi Bersih",
     "Lihat nilai pada Laporan Laba Rugi.",
     "Nilai positif menunjukkan pemasukan melebihi pengeluaran yang dicatat. Nilai negatif menunjukkan defisit."],
    ["Stok Menipis",
     "Periksa produk dengan stok di bawah atau sama dengan batas minimum.",
     "Pertimbangkan pengadaan ulang sebelum produk kehabisan."],
    ["Stok Habis",
     "Lihat jumlah produk dengan stok nol.",
     "Produk tidak memiliki persediaan dan perlu diperiksa sebelum dijual."],
    ["Nilai Modal Persediaan",
     "Modal per unit dikalikan jumlah stok.",
     "Menggambarkan nilai modal yang tertanam dalam persediaan saat ini."],
    ["Potensi Penjualan",
     "Harga jual dikalikan jumlah stok.",
     "Ini estimasi nilai penjualan kotor, bukan laba bersih yang sudah terealisasi."]
]

for row in analysis_rows:
    analysis.append(row)

widths(analysis, {"A": 27, "B": 52, "C": 85})
analysis.freeze_panes = "A4"

# ---------- PETUNJUK ----------
title(guide, "PETUNJUK PENGGUNAAN WORKSHEETPRO", 3)
guide_rows = [
    ["TAHAP", "LANGKAH", "PENJELASAN"],
    ["1", "Isi sheet Transaksi",
     "Isi Tanggal, Deskripsi, Kategori (Pemasukan/Pengeluaran), dan Jumlah (Rp)."],
    ["2", "Isi sheet Produk",
     "Isi nama, SKU, kategori, modal per unit, harga jual, stok saat ini, dan batas minimum stok."],
    ["3", "Periksa Dashboard",
     "Buka Excel menggunakan aplikasi spreadsheet agar rumus dan diagram dihitung."],
    ["4", "Periksa Laba Rugi",
     "Pastikan nilai pemasukan, pengeluaran, dan laba/rugi sesuai transaksi."],
    ["5", "Impor transaksi ke web",
     "Buka WorksheetPro > Spreadsheet > Buka Excel > pilih file ini. Impor transaksi akan mengganti data transaksi yang sedang tersimpan."],
    ["6", "Impor produk ke web",
     "Buka WorksheetPro > Produk & Stok > Impor Excel > pilih file yang sama. Produk akan ditambahkan; SKU duplikat ditolak."],
    ["7", "Simpan perubahan",
     "Setelah impor, periksa tabel di web. Data disimpan pada penyimpanan browser."]
]

for row in guide_rows:
    guide.append(row)

for c in guide[3]:
    c.font = Font(bold=True, color=white)
    c.fill = PatternFill("solid", fgColor=navy)

widths(guide, {"A": 12, "B": 32, "C": 105})
guide.freeze_panes = "A4"

# ---------- GENERAL FORMATTING ----------
for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
    for row in ws.iter_rows():
        for cell in row:
            cell.alignment = Alignment(
                vertical="center",
                wrap_text=True
            )
    for row_num in range(1, ws.max_row + 1):
        ws.row_dimensions[row_num].height = 23

# Excel recalculates formulas when opened
try:
    wb.calculation.fullCalcOnLoad = True
    wb.calculation.forceFullCalc = True
    wb.calculation.calcMode = "auto"
except Exception:
    pass

wb.save(OUTPUT)
print(f"Berhasil dibuat: {OUTPUT.resolve()}")