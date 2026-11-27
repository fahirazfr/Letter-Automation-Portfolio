# DJP Letter Automation – Portfolio Demo

Aplikasi demonstrasi untuk alur pemrosesan surat DJP: validasi Excel, normalisasi NIK/NPWP, matching ke database nasabah dummy, klasifikasi surat, pembuatan SKBN Word, pencatatan history, dan dashboard.

> **PENTING:** Seluruh data dan template dalam folder ini adalah data fiktif untuk portofolio. Bukan dokumen resmi dan tidak boleh digunakan untuk proses operasional. Jangan mengunggah data nasabah/operasional yang sebenarnya.

## Struktur folder

```text
DJP_Automation_Portfolio/
├── dashboard.py
├── processing.py
├── requirements.txt
├── README.md
├── dummy_djp/
│   ├── DJP_01_IBK_KANWIL.xlsx
│   ├── DJP_02_IBK_KPP.xlsx
│   ├── DJP_03_BLK_KPP_LAMPIRAN.xlsx
│   ├── DJP_04_BLK_KPP_TANPA_LAMPIRAN.xlsx
│   └── DJP_05_CAMPURAN_NASABAH.xlsx
├── templates/
│   ├── template_IBK_KANWIL.docx
│   ├── template_IBK_KPP.docx
│   ├── template_BLK_KPP_LAMPIRAN.docx
│   └── template_BLK_KPP_TANPA_LAMPIRAN.docx
├── data/
└── output/
```

## Cara menjalankan di VS Code

1. Ekstrak folder ZIP.
2. Buka folder `DJP_Automation_Portfolio` di VS Code.
3. Buka Terminal pada folder tersebut.
4. Buat virtual environment (opsional tetapi disarankan):

   ```bash
   python -m venv .venv
   ```

5. Aktifkan environment di Windows:

   ```bash
   .venv\Scripts\activate
   ```

6. Install library:

   ```bash
   pip install -r requirements.txt
   ```

7. Jalankan aplikasi:

   ```bash
   python -m streamlit run dashboard.py
   ```

## Alur aplikasi

1. Upload satu file Excel surat DJP.
2. Aplikasi memvalidasi kolom dan isi dasar.
3. Database nasabah dummy dibaca langsung dari kode `processing.py`; tidak ada fitur upload database nasabah.
4. NIK dan NPWP dinormalisasi menjadi digit saja.
5. Matching dilakukan dengan prioritas NIK, kemudian NPWP.
6. Hasil tiap subjek ditandai Nasabah atau Bukan Nasabah. Jika nasabah, CIF ditampilkan.
7. Jika seluruh subjek dalam satu file berstatus Bukan Nasabah, sistem membuat satu dokumen Word yang memuat seluruh subjek. Jika terdapat minimal satu nasabah dalam file, SKBN tidak dibuat sama sekali.
8. Hasil matching dan ringkasan proses disimpan ke SQLite (`data/history.db`).
9. History menjadi sumber data halaman Dashboard.

## Klasifikasi template

| Jenis | Level | Lampiran | Template |
|---|---|---|---|
| IBK | Kanwil | Tidak digunakan | `template_IBK_KANWIL.docx` |
| IBK | KPP | Tidak digunakan | `template_IBK_KPP.docx` |
| BLK | KPP | Ada | `template_BLK_KPP_LAMPIRAN.docx` |
| BLK | KPP | Tidak ada | `template_BLK_KPP_TANPA_LAMPIRAN.docx` |

Untuk demo, klasifikasi case dibantu dari nama file, misalnya `DJP_02_IBK_KPP.xlsx`. Dalam implementasi produksi, deteksi jenis/level surat sebaiknya menggunakan kolom kode/metadata yang sudah disepakati dan divalidasi, bukan hanya nama file.

## Catatan desain dan batasan demo

- Setiap Excel dianggap mewakili satu surat DJP dan dapat berisi beberapa subjek.
- Satu upload menghasilkan maksimal satu dokumen SKBN Word.
- SKBN hanya dibuat jika seluruh subjek dalam satu Excel bukan nasabah. Jika satu atau lebih subjek cocok dengan database, SKBN tidak dibuat untuk file tersebut.
- Jika seluruh subjek adalah nasabah, SKBN tidak dibuat.
- History menggunakan SQLite agar tetap tersimpan setelah aplikasi ditutup.
- Dummy Case 1–4 tidak memiliki subjek yang cocok dengan database nasabah. Case 5 berisi data campuran untuk menguji kondisi ketika minimal satu subjek cocok. Salah satu baris Case 5 sengaja memiliki NIK yang tidak cocok tetapi NPWP cocok untuk mendemonstrasikan fallback matching berdasarkan NPWP. Semua identitas hanya untuk demonstrasi.
- Empat template adalah contoh tata letak portofolio, bukan template legal/operasional.


## Dashboard portfolio visualization

- Tampilan aplikasi menggunakan tema visual hijau, toska, dan putih yang terinspirasi dari nuansa BSI.
- Grafik tren menampilkan simulasi aktivitas selama 14 hari agar dashboard portofolio tetap informatif sebelum banyak file aktual diunggah.
- Pie chart menampilkan komposisi status nasabah dan bukan nasabah.
- Data simulasi hanya untuk demonstrasi visual, bukan data operasional atau riwayat pemrosesan sebenarnya. Riwayat upload aktual tetap ditampilkan terpisah pada bagian bawah dashboard dan menu History.
