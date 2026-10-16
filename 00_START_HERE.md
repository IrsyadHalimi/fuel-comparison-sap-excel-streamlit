# 🎯 START HERE - SAP vs Excel Data Comparison Tool

**Selamat datang!** Anda telah berhasil menginstall aplikasi **SAP vs Excel Data Comparison Tool**.

Dokumen ini adalah panduan cepat untuk memulai. Silakan baca sesuai dengan kebutuhan Anda.

---

## 🚀 Ingin Langsung Menggunakan?

### Opsi 1: Windows Users (Paling Mudah)
```
1. Buka folder: X:\DATA ARTHA\FOG\FUEL DIESEL\GOOD ISSUE FUEL 2026\Apps
2. Double-click file: run.bat
3. Tunggu sampai browser terbuka
4. Aplikasi siap digunakan! ✓
```

### Opsi 2: Command Line Users
```bash
python run.py
```

**Aplikasi akan terbuka di:** http://localhost:8501

---

## 📚 Dokumentasi (Pilih Sesuai Kebutuhan)

### Untuk Pengguna (User)

| Dokumen | Untuk Siapa | Waktu Baca | Konten |
|---------|-----------|-----------|--------|
| **[QUICK_START.md](./QUICK_START.md)** | Semua pengguna | 5 menit | Panduan langsung pakai aplikasi |
| **[README.md](./README.md)** | Pengguna & operator | 15 menit | Dokumentasi lengkap, tips & trik |

### Untuk Tim Teknis (Technical)

| Dokumen | Untuk Siapa | Waktu Baca | Konten |
|---------|-----------|-----------|--------|
| **[PROJECT_STRUCTURE.md](./PROJECT_STRUCTURE.md)** | Developer | 10 menit | Struktur file & teknologi |
| **[TECHNICAL_GUIDE.md](./TECHNICAL_GUIDE.md)** | Developer advanced | 30 menit | Code, API, deployment |
| **[DEPLOYMENT_CHECKLIST.md](./DEPLOYMENT_CHECKLIST.md)** | Project manager | 20 menit | Checklist deployment & testing |

---

## 📁 File-File yang Ada

### Core Application Files (✅ Sudah siap pakai)
```
✓ app.py                    - Aplikasi Streamlit utama (~600 lines)
✓ requirements.txt          - Daftar library Python yang dibutuhkan
✓ run.bat                   - Script untuk menjalankan (Windows)
✓ run.py                    - Script untuk menjalankan (Python)
✓ .streamlit/config.toml    - Konfigurasi tema & settings
```

### Data Files (📊 Sudah ada di folder)
```
✓ FMS_SAP_Export_01.10.2026.xlsx  - Data SAP (existing)
✓ GI.XLSX                         - Data Excel lokal (existing)
```

### Documentation Files (📖 Panduan lengkap)
```
✓ 00_START_HERE.md               - File ini (panduan cepat)
✓ README.md                      - Dokumentasi lengkap
✓ QUICK_START.md                 - Panduan langsung pakai
✓ PROJECT_STRUCTURE.md           - Struktur project & tech stack
✓ TECHNICAL_GUIDE.md             - Panduan teknis untuk developer
✓ DEPLOYMENT_CHECKLIST.md        - Checklist implementasi
```

### Utility Files
```
✓ create_template.py             - Membuat file template contoh
```

---

## ⚡ Quick Features Overview

### Fitur Utama Aplikasi

| Fitur | Deskripsi | Manfaat |
|-------|-----------|---------|
| **📋 Preview Data** | Lihat struktur & isi file | Verifikasi data sebelum perbandingan |
| **🔍 Comparison** | Otomatis bandingkan 2 file | Temukan perbedaan dengan cepat |
| **📊 Summary** | Ringkasan & chart hasil | Monitoring status perbandingan |
| **💾 Export** | Download hasil Excel | Share hasil dengan formatting warna |

### Keunggulan
✅ **Tidak perlu manual formula Excel** - Otomatis semua!
✅ **Visual comparison** - Warna hijau (sama) & merah (berbeda)
✅ **Detail report** - Tahu persis apa yang berbeda di mana
✅ **Multiple columns** - Bisa bandingkan lebih dari 1 kolom
✅ **Easy export** - Download ke Excel dalam sekejap

---

## 🎓 How to Use (Singkat)

### Langkah 1: Jalankan Aplikasi
```bash
python run.py
# atau double-click run.bat (Windows)
```

### Langkah 2: Upload File
- Upload file SAP (format Excel)
- Upload file Excel lokal

### Langkah 3: Pilih Kolom
- Pilih kolom kunci (untuk matching: Equipment ID, Reference, dll)
- Pilih kolom yang ingin dibandingkan (Quantity, Consumption, dll)

### Langkah 4: Jalankan Comparison
- Klik tombol "Jalankan Perbandingan"
- Tunggu sebentar...

### Langkah 5: Lihat Hasil
- Tab "Comparison" → Lihat detail perbandingan
- Tab "Summary" → Lihat chart & statistik
- Tab "Export" → Download hasil Excel

### Langkah 6: Export
- Klik "Export as Excel"
- Download file untuk record/sharing

---

## 🆘 Common Issues & Solutions

### ❌ "Python not found"
**Solusi:** Install Python dari https://www.python.org/

### ❌ "Module not found"
**Solusi:** 
```bash
pip install -r requirements.txt
```

### ❌ Browser tidak terbuka otomatis
**Solusi:** Buka manual: http://localhost:8501

### ❌ File tidak bisa dibaca
**Solusi:** 
- Pastikan file format `.xlsx`
- Pastikan file tidak corrupt (buka di Excel dulu)
- Cek nama sheet (harus sheet pertama)

**Lebih banyak troubleshooting:** Lihat [README.md](./README.md)

---

## 📞 Support & Contact

Untuk pertanyaan atau masalah:
1. Baca dokumentasi yang relevan di folder ini
2. Check bagian Troubleshooting di README.md
3. Hubungi tim development

---

## 🔄 Workflow Contoh

```
SCENARIO: Bandingkan data Fuel Consumption antara SAP dan Excel

1. Siapkan 2 file:
   - SAP Export: FMS_SAP_Export_01.10.2026.xlsx
   - Local Excel: GI.XLSX

2. Jalankan aplikasi:
   - Double-click run.bat ✓

3. Upload files:
   - Upload SAP file
   - Upload Excel file ✓

4. Setup perbandingan:
   - Key column: "Equipment"
   - Compare columns: "Fuel_Consumption_L", "Hour_Used" ✓

5. Jalankan:
   - Klik "Jalankan Perbandingan" ✓

6. Review hasil:
   - Tab Summary: Lihat overview (90% sama, 10% berbeda)
   - Tab Comparison: Lihat detail perbedaan
   - Equipment EQ003: Fuel consumption berbeda (SAP=120, Excel=125) ✓

7. Export:
   - Klik "Export as Excel"
   - Download file: SAP_vs_Excel_Comparison_20261002_120000.xlsx ✓

8. Analyze & Action:
   - Buka Excel result
   - Investigate perbedaan
   - Update yang perlu di Excel atau SAP
   - Compare lagi untuk verify ✓
```

---

## 📊 Data Format Requirements

Aplikasi ini menerima file Excel dengan format:

### Supported File Types
- `.xlsx` (Excel 2010+) ✅ **Recommended**
- `.xls` (Excel 97-2003) ✅ Supported

### Column Requirements
- **Tidak ada** requirement khusus nama kolom
- Anda bisa pilih kolom sendiri di aplikasi
- Datatype bisa: String, Number, Date

### Data Examples

**SAP File Format:**
```
| Equipment | Quantity | Fuel_Consumption | Hour_Used |
|-----------|----------|------------------|-----------|
| EQ001     | 10       | 150              | 480       |
| EQ002     | 15       | 200              | 520       |
```

**Excel File Format:**
```
| Equipment | Quantity | Fuel_Consumption | Hour_Used |
|-----------|----------|------------------|-----------|
| EQ001     | 10       | 150              | 480       |
| EQ002     | 15       | 200              | 520       |
```

---

## 🎯 Next Steps

### Option 1: Langsung Pakai
1. Baca [QUICK_START.md](./QUICK_START.md) (5 menit)
2. Jalankan aplikasi
3. Upload file Anda

### Option 2: Deep Dive Teknis
1. Baca [PROJECT_STRUCTURE.md](./PROJECT_STRUCTURE.md)
2. Baca [TECHNICAL_GUIDE.md](./TECHNICAL_GUIDE.md)
3. Customize sesuai kebutuhan

### Option 3: Implementasi Organisasi
1. Baca [DEPLOYMENT_CHECKLIST.md](./DEPLOYMENT_CHECKLIST.md)
2. Setup training untuk team
3. Deploy ke production

---

## 📈 Version Information

| Item | Value |
|------|-------|
| **Application Version** | 1.0 |
| **Streamlit Version** | 1.28.1+ |
| **Python Version Required** | 3.8+ |
| **Created** | 2026-10-02 |
| **Status** | ✅ Ready for Production |

---

## 🎉 Enjoy!

**Semoga aplikasi ini membantu mempermudah pekerjaan Anda!**

Jangan ragu untuk memberikan feedback atau saran untuk improvement. 

Happy comparing! 🚀

---

<div align="center">

**Made with ❤️ for Fuel Management System**

**[← Back to Docs](./README.md)** | **[Quick Start →](./QUICK_START.md)**

</div>
