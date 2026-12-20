# Panduan Pengguna Excel Learning Agent (Bahasa Indonesia)

Dokumen ini menjelaskan cara memasang, mengonfigurasi, menggunakan **Formula Builder lintas-sheet**, serta mengatasi kendala umum pada **Excel Learning Agent**.

---
 
## 1. Pengenalan & Prinsip Kerja

**Excel Learning Agent** adalah aplikasi desktop Windows berbasis **Tauri 2**, **Rust**, **TypeScript**, dan **Calamine** yang dirancang dengan tiga prinsip utama:

- **Offline-first (Lokal Sepenuhnya)**: Tidak ada panggilan jaringan, cloud, LLM/AI eksternal, API key, atau telemetri. Semua pemindaian metadata, validasi referensi, dan pembuatan formula dilakukan secara lokal di perangkat Anda.
- **Strictly Read-Only (Hanya Baca)**: Pada Fase 1, file Excel asli (`.xlsx`, `.xlsm`, `.xls`) hanya dibuka untuk dibaca. Byte file asli tidak pernah diubah, ditimpa, atau ditulis ulang.
- **Tanpa Substitusi Diam-Diam (No Silent Substitution)**: Jika fungsi yang Anda minta tidak didukung di versi Excel target (misalnya `XLOOKUP` pada Excel 2019), aplikasi **tetap mempertahankan formula asli** dan menampilkan peringatan kompatibilitas beserta alternatif eksplisit dan perbedaan semantiknya.

---

## 2. Persyaratan Sistem & Instalasi (Windows)

Pastikan komponen berikut tersedia di Windows 10/11:

- **Microsoft Edge WebView2 Runtime** (umumnya sudah terpasang di Windows 10/11)
- **Node.js** (18+ direkomendasikan) dan **npm**
- **Rust & Cargo** (`x86_64-pc-windows-msvc` toolchain)
- **Visual Studio 2022 Build Tools** dengan komponen *Desktop development with C++* (menyediakan `link.exe`)

Langkah penyiapan awal (jalankan di root proyek):

```powershell
npm install
```

---

## 3. Menjalankan Aplikasi & Pengaturan Formula Builder

Jalankan aplikasi dalam mode pengembangan desktop:

```powershell
npm run tauri:dev
```

Di dalam tab **Formula Builder**, Anda dapat mengatur opsi berikut:

| Pengaturan | Fungsi |
| --- | --- |
| **Intent** | Mengelompokkan template berdasarkan tujuan: *Basic Cleanup*, *Math / Reconciliation*, *Cross-Sheet Lookup*, *Duplicate / Anomaly Audit*, dan *Dynamic Array*. |
| **Template** | Memilih pola formula sesuai *Intent* (termasuk `SUMIFS`, `COUNTIFS`, `XLOOKUP`, `INDEX/MATCH`, `VLOOKUP`, `Reconcile Variance`, `Duplicate Flag`, `FILTER`, `UNIQUE`, dan `SORT`). |
| **Target Excel Version** | Menentukan versi Excel tujuan (`Excel 2010` s.d. `Microsoft 365`) untuk pemeriksaan kompatibilitas fungsi. |
| **Reference Style** | Memilih gaya referensi sel/rentang: **A1 Relative** (`D5:D20`), **$A$1 Absolute** (`$D$5:$D$20`), **Mixed $A5** (kunci kolom), **Mixed A$5** (kunci baris), atau **Structured Table** (`NamaTabel[Kolom]`). |
| **Prefix primary sheet** | Menambahkan prefiks nama sheet pada referensi utama (contoh: `SCM_TX_530!`). Prefiks otomatis ditambahkan untuk sheet target bila berbeda dari sheet utama. |
| **Table Name** | Muncul saat gaya **Structured Table** dipilih; otomatis mengisi nama tabel aman dari nama sheet, dan dapat diubah bebas. |

---

## 4. Jaminan Keamanan Read-Only (Fase 1)

- File workbook yang dipilih melalui tombol *Open Workbook* atau *drag-and-drop* dibaca melalui pembaca **read-only** Calamine.
- Formula pada workbook asli diekstrak sebagai teks beserta *cached value* yang tersimpan di dalam file (tidak dihitung ulang).
- Formula yang dihasilkan di tab **Formula Builder** hanya untuk **inspeksi dan salin/tempel (*copy/paste*)** ke Excel Anda sendiri. Aplikasi tidak menulis balik ke file sumber.
- File `.xlsm` (berisi makro VBA) dapat dibaca data dan formulanya secara aman; makro tidak pernah diparsing atau dieksekusi.

---

## 5. Panduan Cross-Sheet Formula Builder

Tab **Formula Builder** memungkinkan Anda memilih **dua sheet berbeda** dan **kolom mana saja** secara bebas.

### A. Deteksi Otomatis Baris Header (`header_row + 1`)

- Setiap sheet menggunakan hasil deteksi `header_row_number` masing-masing dari pemindai.
- Jika *Primary Sheet* (`SCM_TX_530`) memiliki header di **baris 4**, maka rentang data otomatis dimulai dari **baris 5** (misalnya `B5` dan `D5:D20`), **bukan** selalu `A2`.
- Jika *Target Sheet* (`2026 Master Parts`) memiliki header di **baris 1**, maka rentang target otomatis dimulai dari **baris 2** (`'2026 Master Parts'!$B$2:$B$12`).
- Nama sheet yang mengandung spasi, karakter khusus, diawali angka, atau menyerupai alamat sel (seperti `Q1` atau `2026 Master Parts`) otomatis dikutip dengan tanda petik tunggal dan escaping `''`.

### B. Lookup Lintas-Sheet (`XLOOKUP`, `INDEX/MATCH`, `VLOOKUP`)

1. Buka tab **Formula Builder**, lalu pilih Intent **Cross-Sheet Lookup**.
2. Pada bagian **Source / Anchor Sheet**:
   - Pilih **Primary Sheet** (contoh: `SCM_TX_530`).
   - Pilih **Source Key Column** (contoh: `PartCode`).
   - Nilai pencarian otomatis memakai sel anchor baris pertama data (`Auto: B5 from SCM_TX_530 (Row 5)`). Isi *Lookup Value Override* hanya jika ingin mengganti manual.
3. Pada bagian **Target / Secondary Sheet**:
   - Pilih **Target Sheet** yang berbeda (contoh: `2026 Master Parts`).
   - Pilih **Target Key Column** (contoh: `SKU`).
   - Pilih **Return Column** (contoh: `UnitCost`).
4. Pilih **Target Excel Version** dan **Reference Style**.
5. Klik **Generate Formula** (atau langsung berubah saat opsi diganti), lalu klik **Copy Formula**.

Contoh hasil lintas-sheet:

- **XLOOKUP (Excel 2021+)**:
  ```excel
  =XLOOKUP($B$5, '2026 Master Parts'!$B$2:$B$12, '2026 Master Parts'!$D$2:$D$12, "Missing", 0)
  ```
- **INDEX/MATCH (Excel 2010+)**:
  ```excel
  =INDEX('2026 Master Parts'!$D$2:$D$12, MATCH(B5, '2026 Master Parts'!$B$2:$B$12, 0))
  ```
- **VLOOKUP (Excel 2010+)**:
  ```excel
  =VLOOKUP(B5, '2026 Master Parts'!B2:D12, 3, FALSE)
  ```
  Nilai `col_index_num` (`3`) dihitung otomatis dari jarak antara kolom `SKU` (B) dan `UnitCost` (D).

### C. Peringatan Kolom Kiri `VLOOKUP`

Jika Anda memilih **VLOOKUP Exact** dan **Return Column** berada di sebelah **kiri** **Target Key Column** (misalnya kunci di kolom `B` dan hasil di kolom `A`), generator menolak menghasilkan offset negatif dan menampilkan rekomendasi sesuai versi Excel target:

- Untuk **Excel 2019 atau lebih lama**: menyarankan **INDEX/MATCH** (dan mencatat bahwa `XLOOKUP` memerlukan Excel 2021+).
- Untuk **Excel 2021 / Microsoft 365**: menyarankan **XLOOKUP** atau **INDEX/MATCH**.

Aplikasi **tidak pernah mengganti `VLOOKUP` menjadi fungsi lain secara diam-diam**.

### D. Multi-Kriteria (`SUMIFS`, `COUNTIFS`, Lookup 2 Kondisi)

1. Pilih template **SUMIFS Multi-Criteria**, **COUNTIFS Multi-Criteria**, **XLOOKUP Exact**, atau **INDEX / MATCH Exact**.
2. Centang **Add 2nd condition (multi-criteria)**.
3. Pilih **Condition 2 Sheet**, **Condition 2 Column**, dan isi **Condition 2 Value / Cell**.
4. Pada `INDEX/MATCH` multi-kriteria untuk Excel 2019 ke bawah, catatan **Clause Breakdown** akan mengingatkan bahwa rumus memerlukan entri array **Ctrl+Shift+Enter (CSE)**.

### E. Clause Breakdown & Validasi

- **Clause Breakdown** membedah setiap bagian formula (`Lookup Value`, `Table Array`, `Column Index`, `Criteria Pair`, dll.) dengan penjelasan singkat.
- Ekspresi panjang otomatis membungkus (*wrap*) dan dapat digulir secara horizontal jika diperlukan.
- Panel **Validation** menampilkan pemeriksaan sintaks dasar dan referensi secara offline.

---

## 6. Troubleshooting (Pemecahan Masalah)

### `error: linker 'link.exe' not found` saat menjalankan `cargo test`

Visual Studio 2022 Build Tools terpasang, tetapi environment `PATH` belum memuat MSVC x64. Jalankan melalui `vcvars64.bat`:

```powershell
cmd /c 'call "C:\Program Files (x86)\Microsoft Visual Studio\2022\BuildTools\VC\Auxiliary\Build\vcvars64.bat" && cargo test --manifest-path .\src-tauri\Cargo.toml --lib'
```

### Workbook gagal dibuka (Encrypted / Invalid / Unsupported)

- **Encrypted / Password-Protected**: Fase 1 belum mendukung dekripsi file Excel berpassword. Hapus password pada salinan lokal terlebih dahulu jika ingin memindai metadata.
- **Invalid / Corrupted**: File mungkin rusak, kosong (0 byte), atau berupa format lain (seperti `.csv`) yang diganti ekstensinya menjadi `.xlsx`.
- **Unsupported Format**: Format yang didukung pada Fase 1 adalah `.xlsx`, `.xlsm`, dan `.xls`.

### Formula tampil tanpa *Cached Value*

Pesan `"formula cell(s) have no cached result stored in the file"` berarti file Excel belum pernah dihitung ulang & disimpan oleh Excel. Fase 1 tidak menjalankan mesin evaluasi ulang Excel.

### Peringatan kompatibilitas merah/kuning di Formula Builder

- Periksa **Target Excel Version**. Fungsi seperti `XLOOKUP`, `FILTER`, `UNIQUE`, dan `SORT` memerlukan **Excel 2021 / Microsoft 365**; `TEXTJOIN` memerlukan **Excel 2019+**.
- Gunakan kartu **Alternatives** untuk membandingkan opsi versi lama beserta perbedaan semantiknya sebelum menyalin ke Excel.

### Dropdown atau tombol di Formula Builder terpotong

- Panel Formula Builder memiliki guliran internal terpisah dari daftar worksheet di sisi kiri.
- Gulir area konten Formula Builder secara vertikal untuk mengakses semua bagian, dan gulir tabel **Clause Breakdown** secara horizontal bila ekspresi sangat panjang.
