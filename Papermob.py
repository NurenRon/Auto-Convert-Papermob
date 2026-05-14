from PIL import Image
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Border, Side

# Buka gambar
img = Image.open("Formasi 6.png").convert("RGB")
width, height = img.size

# Buat workbook dan worksheet
wb = Workbook()
ws = wb.active

# Format border
border = Border(
    left=Side(style='thin'),
    right=Side(style='thin'),
    top=Side(style='thin'),
    bottom=Side(style='thin')
)

# Loop untuk isi Excel sesuai pixel
counter = 1
for y in range(height):
    for x in range(width):
        r, g, b = img.getpixel((x, y))
        hex_color = f"{r:02X}{g:02X}{b:02X}"

        cell = ws.cell(row=y+1, column=x+1)
        cell.fill = PatternFill(start_color=hex_color, end_color=hex_color, fill_type="solid")
        cell.border = border
        cell.value = counter  # opsional: bisa pakai f"{x+1},{y+1}" atau kosong
        counter += 1

# Simpan ke file
wb.save("Papermob_Output.xlsx")
