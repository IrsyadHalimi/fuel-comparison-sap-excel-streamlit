# Context: Streamlit App — Rekonsiliasi SAP vs Manual (Excel)

## Latar Belakang & Tujuan
Tim saat ini mencatat konsumsi material/BBM secara manual di Excel (berdasarkan selisih flowmeter awal-akhir per equipment) dan juga mencatat transaksi yang sama di SAP. Proses pengecekan kecocokan antara kedua sumber ini masih dilakukan manual, sehingga sulit melacak:
- Transaksi yang ada di Excel tapi tidak tercatat di SAP (atau sebaliknya)
- Selisih nilai consume antara SAP dan Excel manual

Tujuan aplikasi: menyediakan tool self-service (Streamlit) agar proses rekonsiliasi ini lebih cepat, konsisten, dan menghasilkan laporan evidence yang bisa langsung dikirim ke stakeholder sebagai bukti bahwa data SAP dan Manual sudah sinkron (atau untuk menunjukkan selisih yang masih perlu di-adjust).

## Sumber Data
- **Cara input**: User mengupload dua file secara manual setiap kali membuka/menjalankan sesi perbandingan (tidak ada folder/path tetap yang dibaca otomatis).
  - File 1: Data export dari SAP (format .xlsx atau .csv)
  - File 2: Data Manual (format .xlsx), berisi pencatatan flowmeter per equipment
- **Nama kolom berbeda di kedua file** (tidak ada standar penamaan yang sama), sehingga aplikasi perlu menyediakan UI mapping kolom secara eksplisit, minimal untuk:
  - Kolom kunci equipment / nomor SAP (dipakai sebagai join key antar kedua file)
  - Kolom jumlah/quantity transaksi di SAP
  - Kolom nilai consume di SAP
  - Kolom nilai consume di Excel Manual — **Excel manual sudah memiliki kolom consume jadi (hasil pengurangan flowmeter akhir - flowmeter awal), jadi aplikasi tidak perlu menghitung ulang dari flowmeter awal/akhir**, tinggal mapping ke kolom consume yang sudah ada.
  - (Opsional, untuk konteks/debug saja — bukan untuk dihitung ulang) kolom flowmeter awal & flowmeter akhir di Excel manual, kalau user ingin ditampilkan sebagai referensi di tabel detail.

## Parameter yang Dibandingkan
1. **Jumlah transaksi per equipment/nomor SAP** — apakah jumlah transaksi yang masuk di SAP sama dengan jumlah transaksi di Excel manual, per equipment.
2. **Nilai consume per equipment** — nilai consume di SAP dibandingkan dengan nilai consume di Excel manual (yang merupakan hasil pengurangan flowmeter akhir - flowmeter awal, sudah tersedia sebagai kolom jadi di Excel).

## Aturan Pencocokan (Matching) & Penanganan Selisih
- Perbandingan dilakukan **per equipment/nomor SAP** sebagai key.
- **Tidak menggunakan toleransi otomatis/threshold** — setiap kali ada selisih (sekecil apapun), aplikasi harus **menampilkan secara eksplisit**:
  - Equipment/nomor SAP yang bersangkutan
  - Nilai di SAP vs nilai di Excel Manual (baik untuk jumlah transaksi maupun nilai consume)
  - Besar selisih (absolut, dan persentase jika relevan)
  - **Indikasi/analisis kemungkinan penyebab selisih** — karena ini butuh penalaran kontekstual (bukan sekadar hitungan), pendekatannya:
    - Aplikasi memberi beberapa **kategori penyebab umum** yang bisa dipilih/disarankan secara rule-based sebagai starting point, contoh: "Transaksi belum diinput di SAP", "Transaksi belum dicatat di Manual", "Kemungkinan salah input flowmeter", "Perbedaan periode cut-off tanggal", "Pembulatan satuan", dll.
    - User tetap bisa menambahkan/mengedit catatan analisis secara manual per baris (karena root cause sebenarnya sering butuh pengetahuan lapangan yang tidak bisa ditebak otomatis oleh sistem).
- **Transaksi yang hanya ada di salah satu sisi** harus dipisahkan dengan jelas menjadi dua kelompok:
  - Ada di Excel Manual tapi tidak ada di SAP
  - Ada di SAP tapi tidak ada di Excel Manual

## Fitur Adjustment
- User dapat memberi catatan/alasan adjustment secara manual untuk setiap baris yang memiliki selisih (reason/notes, dan status seperti "Sudah di-adjust" / "Masih open" / "Confirmed difference - accepted").
- Catatan adjustment ini harus ikut tersimpan dan muncul di hasil export sebagai bagian dari evidence/audit trail.

## Summary & Visualisasi
Ditampilkan di dalam app (bukan hanya di file export):
- Ringkasan jumlah total equipment yang dibandingkan, jumlah yang match sempurna, jumlah yang ada selisih, jumlah yang hanya ada di salah satu sumber.
- Breakdown/visualisasi (chart) per equipment atau per kategori penyebab selisih — misalnya bar chart top equipment dengan selisih terbesar, pie/donut chart proporsi match vs mismatch vs missing-di-salah-satu-sisi.
- Visualisasi harus membantu stakeholder langsung menangkap "secara keseluruhan seberapa sinkron data SAP vs Manual", bukan hanya tabel mentah.

## Export / Laporan Evidence
- Hasil akhir harus bisa diexport ke Excel (multi-sheet), ditujukan sebagai **bukti formal ke stakeholder** bahwa data SAP dan Manual sudah dicek dan sinkron (atau untuk mendokumentasikan selisih yang ada beserta status adjustment-nya). Sheet yang dibutuhkan minimal:
  1. Summary (ringkasan angka-angka utama)
  2. Detail Matched (yang cocok sempurna)
  3. Detail Mismatch (ada selisih, lengkap dengan nilai SAP, nilai Manual, besar selisih, kategori/analisis penyebab, catatan adjustment, status)
  4. Hanya ada di Excel Manual (tidak ada di SAP)
  5. Hanya ada di SAP (tidak ada di Excel Manual)

## Catatan Lingkup (Scope)
- Ini adalah dokumen **context/requirement**, bukan rencana implementasi kode — sesuai permintaan user, tahap ini hanya menyusun pemahaman kebutuhan secara lengkap sebelum masuk ke pembuatan program Streamlit-nya.
- Detail teknis implementasi (struktur file Python, library spesifik, algoritma matching persis, UI mapping kolom, dsb.) akan dibahas pada tahap berikutnya ketika user siap untuk mulai membangun programnya.
