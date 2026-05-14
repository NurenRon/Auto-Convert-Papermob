# Papermob Excel Toolkit

Toolkit Python untuk mengubah gambar menjadi formasi papermob berbasis Excel dan memproses formasi tersebut menjadi tampilan per kolom secara otomatis.

Project ini terdiri dari dua sistem utama:

1. **Image to Excel Converter**
   - Mengubah gambar menjadi grid warna di Excel berdasarkan pixel gambar.

2. **Formasi Per Kolom Converter**
   - Memproses workbook formasi dan memisahkan setiap kolom ke sheet terpisah.

Toolkit ini cocok digunakan untuk:
- Papermob
- Pixel art
- Mapping posisi peserta
- Penyusunan formasi acara
- Analisis formasi per kolom

---

# 📦 Requirements

Pastikan Python sudah terinstall.

Install library berikut:

```bash
pip install pillow openpyxl
```

---

# 📁 Struktur Project

```plaintext
Project/
│
├── Papermob.py
├── Papermob Formasi.py
├── Formasi 6.png
├── Papermob All.xlsx
└── README.md
```

---

# 🖼️ SISTEM 1 — Image to Excel Converter

## 📌 Fungsi

Program `Papermob.py` digunakan untuk:
- Membaca gambar
- Mengambil warna setiap pixel
- Mengubah pixel menjadi warna cell Excel
- Membuat formasi papermob otomatis

---

## ▶ Cara Menggunakan

### 1. Siapkan Gambar

Masukkan gambar ke folder project.

Nama default gambar:

```plaintext
Formasi 6.png
```

Jika ingin mengganti nama file:

```python
img = Image.open("Formasi 6.png").convert("RGB")
```

Contoh:

```python
img = Image.open("gambar_saya.png").convert("RGB")
```

---

### 2. Jalankan Program

```bash
python Papermob.py
```

---

### 3. Hasil Output

Program akan menghasilkan:

```plaintext
Papermob_Output.xlsx
```

Workbook ini berisi:
- Grid warna berdasarkan pixel gambar
- Border otomatis
- Penomoran cell

---

## 🧠 Cara Kerja

```plaintext
Gambar
   ↓
Pixel RGB
   ↓
HEX Color
   ↓
Cell Excel
```

---

# 📊 SISTEM 2 — Formasi Per Kolom Converter

## 📌 Fungsi

Program `Papermob Formasi.py` digunakan untuk:
- Membaca workbook formasi
- Mengambil setiap kolom dari semua sheet
- Membuat sheet baru berdasarkan kolom
- Menyusun seluruh formasi secara berdampingan

---

## 📘 Format Input

Input berupa workbook `.xlsx` yang memiliki beberapa sheet formasi.

Contoh:

```plaintext
Papermob All.xlsx
│
├── Sheet1
├── Sheet2
├── Sheet3
└── dst...
```

---

## ▶ Cara Menggunakan

### 1. Siapkan File Workbook

Masukkan workbook ke folder project.

Nama default:

```plaintext
Papermob All.xlsx
```

Jika ingin mengganti nama file:

```python
input_path = Path("Papermob All.xlsx")
```

---

### 2. Jalankan Program

```bash
python "Papermob Formasi.py"
```

---

### 3. Hasil Output

Program menghasilkan:

```plaintext
Output_Papermob_Per_Kolom_SideBySide.xlsx
```

Isi workbook:
- Sheet berdasarkan nomor kolom
- Semua formasi disusun side-by-side
- Warna cell tetap dipertahankan

---

# 📊 Contoh Konsep Output

Misalnya:
- Terdapat 5 formasi
- Tiap formasi memiliki 10 kolom

Maka:
- Output memiliki 10 sheet
- Nama sheet:
  - Kolom 1
  - Kolom 2
  - dst...

---

# 🎨 Fitur

## Image to Excel Converter

✅ Konversi gambar ke Excel  
✅ Membaca warna pixel RGB  
✅ Border otomatis  
✅ Penomoran otomatis cell  
✅ Support pixel art  

---

## Formasi Per Kolom Converter

✅ Membaca banyak sheet  
✅ Memisahkan berdasarkan kolom  
✅ Menyalin warna otomatis  
✅ Label formasi otomatis  
✅ Side-by-side layout  

---

# ⚠ Catatan Penting

## Ukuran Gambar

Semakin besar gambar:
- Semakin lama proses
- Semakin besar ukuran workbook

Disarankan:
- 50x50
- 100x100
- 150x150

---

## Ukuran Sheet Harus Sama

Pada sistem formasi:
- Semua sheet harus memiliki ukuran grid yang sama
- Program menggunakan sheet pertama sebagai referensi

---

# 🔧 Customisasi

---

## Menghilangkan Angka pada Cell

Ubah:

```python
cell.value = counter
```

Menjadi:

```python
cell.value = ""
```

atau:

```python
cell.value = None
```

---

## Mengubah Nama Output

### Sistem 1

```python
wb.save("Papermob_Output.xlsx")
```

### Sistem 2

```python
wb_output.save("Output_Papermob_Per_Kolom_SideBySide.xlsx")
```

---

## Mengubah Jarak Antar Formasi

Ubah:

```python
start_col = formasi_index * 2 + 1
```

Contoh jarak lebih lebar:

```python
start_col = formasi_index * 3 + 1
```

---

# 📌 Library yang Digunakan

- Pillow (PIL)
- openpyxl
- pathlib

---

# 👨‍💻 Author

Papermob Excel Toolkit using Python.