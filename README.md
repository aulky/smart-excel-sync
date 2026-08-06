# Excel Worksheet Copier Automation (Windows VBScript + Batch)

Automasi Windows berbasis **VBScript** dan **Batch Script** untuk menyalin (*copy*) seluruh *worksheet* dari satu file Excel (File Sumber / File A) ke file Excel lain (File Tujuan / File B) secara otomatis tanpa perlu membuka aplikasi Microsoft Excel secara manual.

---

## 📌 Fitur Utama

- **100% Native Windows & MS Excel:** Berjalan langsung di Windows (menggunakan `wscript.exe` / `cscript.exe` dan Excel COM Object API) tanpa memerlukan instalasi perangkat lunak atau *library* tambahan.
- **Dukungan File `.xlsx` Standar:** Tidak memerlukan makro VBA internal (`.xlsm`), sehingga aman dari *Macro Security Block* Windows.
- **Proses Background (*Hidden Mode*):** Aplikasi Excel berjalan secara tersembunyi (`Visible = False`) sehingga tidak mengganggu aktivitas pengguna di komputer.
- **Presisi Tinggi (Format, Font & Detail):**
  - Meng-copy data, formula/rumus, warna sel, *border*, *font*, *alignment*, dan format tanggal/angka.
  - Menyelaraskan **lebar kolom (*column width*)** secara otomatis (`PasteSpecial 8`).
- **Urutan Sheet 100% Persis:**
  - Menyusun urutan tab *worksheet* di File Tujuan agar sama persis dengan susunan tab di File Sumber dari kiri ke kanan.
- **Penimpaan Bersih (*Clean Overwrite*):**
  - Jika nama *sheet* sudah ada di File Tujuan, isinya dibersihkan (`wsDest.Cells.Clear`) lalu ditimpa dengan data terbaru dari File Sumber.
  - Jika nama *sheet* belum ada, *sheet* baru akan dibuat secara otomatis di posisi urutan yang sesuai.
- **Proteksi File Sumber:** File Sumber (File A) dibuka dalam mode *Read-Only* dan ditutup tanpa menyimpan perubahan (`Close False`), memastikan data asli tetap aman.
- **Interaktif & Mengingat Riwayat Path (*Last Path History*):**
  - Menyimpan path terakhir ke file `last_paths.txt`.
  - Memberikan menu interaktif (Opsi 1: Pakai Path Sebelumnya, Opsi 2: Input Path Baru).
- **Progres Real-Time & Handling Error:**
  - Menampilkan laporan tahapan *step-by-step* di layar konsol CMD.
  - Menangani error secara aman (*graceful cleanup*) agar proses Excel tidak menggantung di Windows Task Manager.

---

## 📁 Struktur Project

```text
automationScriptExcel/
├── JalankanSaya.bat       # Trigger Batch script interaktif & konsol UI
├── CopySheets.vbs         # Core logic automation (Excel COM API)
├── last_paths.txt         # File penyimpanan histori path terakhir (otomatis dibuat)
└── README.md              # Dokumentasi lengkap project
```

---

## ⚙️ Prasyarat Sistem

1. **Sistem Operasi:** Windows 10 / Windows 11 (32-bit atau 64-bit).
2. **Perangkat Lunak:** Microsoft Excel ter-install di komputer.
3. **Komponen Bawaan:** Windows Script Host (`cscript.exe` / `wscript.exe`) — *bawaan Windows*.

---

## 🚀 Cara Penggunaan

### Cara 1: Menggunakan Jendela Interaktif (Double-Click `.bat`)

1. Double-click file **`JalankanSaya.bat`**.
2. Jendela Command Prompt akan muncul. Jika sebelumnya pernah dijalankan, script akan menampilkan riwayat path terakhir:
   ```text
   ===================================================
       AUTOMATION EXCEL SHEET COPIER
   ===================================================

   [PILIHAN PATH EXCEL]
   1. Gunakan Path Sebelumnya (Last Path):
      Source (File A)      : C:\Users\M S I\Downloads\List UMKM 2026.xlsx
      Destination (File B) : C:\Users\M S I\Downloads\Book1.xlsx

   2. Masukkan Path Baru (New Path)

   Pilih opsi (1/2):
   ```
3. **Pilih Opsi:**
   - **Ketik `1`:** Untuk langsung menjalankan automasi dengan path di atas.
   - **Ketik `2`:** Untuk memasukkan path baru. Anda dapat langsung memasukkan path secara manual atau meng-seret (*drag-and-drop*) file Excel dari Windows Explorer ke jendela CMD.

---

### Cara 2: Menjalankan via Command Line (CLI Arguments)

Anda dapat memanggil `JalankanSaya.bat` langsung dari Terminal / Command Prompt dengan menyertakan dua parameter path:

```cmd
JalankanSaya.bat "C:\Path\Ke\FileSumber.xlsx" "C:\Path\Ke\FileTujuan.xlsx"
```

---

### Cara 3: Penjadwalan Otomatis via Windows Task Scheduler

Script ini dirancang agar dapat berjalan secara otomatis tanpa interaksi manusia (misalnya setiap jam 8 pagi atau setiap minggu):

1. Buka **Task Scheduler** di Windows (`Win + R` -> ketik `taskschd.msc` -> Enter).
2. Di panel kanan, klik **Create Basic Task...**
3. Beri Nama (contoh: `Auto Copy Excel Sheets`) dan tentukan Pemicu (*Trigger*), misal *Daily* / *Weekly*.
4. Pada bagian **Action**, pilih **Start a program**.
5. Isi formulir sebagai berikut:
   - **Program/script:** `C:\Windows\System32\cmd.exe`
   - **Add arguments (optional):**
     ```text
     /c ""C:\Users\M S I\Downloads\automationScriptExcel\JalankanSaya.bat" "C:\Path\FileA.xlsx" "C:\Path\FileB.xlsx""
     ```
   - **Start in (optional):**
     ```text
     C:\Users\M S I\Downloads\automationScriptExcel
     ```
6. Klik **Finish**. Pendaftaran selesai.

---

## 🛠️ Penanganan Masalah & Debugging (Troubleshooting)

| Gejala Error | Kemungkinan Penyebab | Solusi |
| :--- | :--- | :--- |
| `[ERROR] Gagal membuka Microsoft Excel application` | Microsoft Excel belum ter-install di Windows. | Pastikan Microsoft Excel sudah ter-install dan dapat dibuka secara normal. |
| `[ERROR] Gagal membuka file sumber` / `file tujuan` | Path file salah, atau file sedang dibuka secara eksklusif oleh pengguna lain. | 1. Periksa kembali kebenaran path file.<br>2. Tutup file Excel tersebut jika sedang terbuka di layar. |
| Window CMD langsung tertutup secara mendadak | Terjadi kesalahan sintaks parser pada batch script lokal. | Gunakan file `JalankanSaya.bat` versi terbaru yang sudah diperbaiki tanpa sintaks `::` di dalam blok `if/for`. |
| Data lama di File B masih tersisa | - | Script secara otomatis melakukan `wsDest.Cells.Clear` sebelum menyalin data baru dari File A. |

---

## 🔒 Catatan Keamanan & Praktik Terbaik

- **Tanpa Perubahan File Sumber:** Script membuka File A dengan opsi `ReadOnly = True` dan menutupnya menggunakan `wbSource.Close False` sehingga File A tidak pernah tersimpan/berubah.
- **Pembersihan Resource COM:** Ketika terjadi error di tengah jalan, subroutine `Cleanup` pada VBScript akan dipanggil secara otomatis untuk menutup *workbook* dan menghentikan proses `excelApp.Quit`, sehingga tidak ada proses Excel "hantu" yang tertinggal di Windows Task Manager.

---
