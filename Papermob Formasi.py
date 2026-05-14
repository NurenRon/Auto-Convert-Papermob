from openpyxl import load_workbook, Workbook
from openpyxl.styles import PatternFill
from pathlib import Path

# Load workbook input
input_path = Path("Papermob All.xlsx")  # Ubah path jika perlu
wb_input = load_workbook(input_path)

# Ambil ukuran dari sheet pertama sebagai referensi
first_sheet = wb_input[wb_input.sheetnames[0]]
max_cols = first_sheet.max_column
max_rows = first_sheet.max_row
total_formasi = len(wb_input.sheetnames)

# Buat workbook output baru
wb_output = Workbook()
wb_output.remove(wb_output.active)

# Proses per kolom
for col_index in range(1, max_cols + 1):
    sheet_output = wb_output.create_sheet(title=f"Kolom {col_index}")
    
    for formasi_index, sheet_name in enumerate(wb_input.sheetnames):
        sheet_input = wb_input[sheet_name]
        start_col = formasi_index * 2 + 1  # Jarak antar formasi (1 kolom kosong)

        # Tambahkan label nama formasi di baris pertama
        sheet_output.cell(row=1, column=start_col, value=f"Formasi {formasi_index + 1}")

        # Salin data per baris
        for row_index in range(1, max_rows + 1):
            input_cell = sheet_input.cell(row=row_index, column=col_index)
            output_cell = sheet_output.cell(row=row_index + 1, column=start_col, value=input_cell.value)

            # Salin warna sel jika ada
            if input_cell.fill and input_cell.fill.patternType == "solid":
                fill_color = input_cell.fill.fgColor.rgb
                if fill_color:
                    output_cell.fill = PatternFill(
                        start_color=fill_color,
                        end_color=fill_color,
                        fill_type="solid"
                    )

# Simpan workbook output
wb_output.save("Output_Papermob_Per_Kolom_SideBySide.xlsx")
