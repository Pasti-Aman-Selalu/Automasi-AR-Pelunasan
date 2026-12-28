# 📦 Otomasi Cek Orderan Gandul (Piutang & Google Sheets)

Sistem otomasi berbasis Python untuk mengunduh data *order pending* dari Google Sheets, membersihkan laporan piutang (`Piutang.xls`), mengekstrak rincian faktur dari komentar/catatan sel, mencocokkan status pembayaran terhadap data piutang terbaru, lalu memperbarui ( *write-back*) nilai dan catatan sel kembali ke Google Sheets secara otomatis.

---

## 📋 Daftar Isi

* [Fitur Utama](#-fitur-utama)
* [Alur Kerja Sistem](#-alur-kerja-sistem)
* [Struktur Folder & File](#-struktur-folder--file)
* [Prasyarat & Instalasi](#-prasyarat--instalasi)
* [Konfigurasi `credentials.json` (Google API)](#-konfigurasi-credentialsjson-google-api)
* [Panduan Lengkap `config.conf`](#-panduan-lengkap-configconf)
* [Cara Menjalankan](#-cara-menjalankan)
* [Output File](#-output-file)
* [Pemecahan Masalah (Troubleshooting)](#-pemecahan-masalah-troubleshooting)

---

## ✨ Fitur Utama

* **Orkestrasi Satu Klik**: Cukup jalankan satu skrip utama (`Jalankan Cek Orderan Gandul.py`) untuk menjalankan 6 tahapan proses secara berurutan.
* **Sanitasi Data Otomatis**: Mengunduh sheet target dari Google Sheets, mengonversi *Excel Table* ke range biasa, memperbaiki warna font/tema (`dk1`), dan memperbaiki rumus yang rusak.
* **Pembersihan Laporan Piutang (`Piutang.xls`)**: Mendeteksi posisi header secara dinamis, menstandarkan format tanggal Indonesia, dan memformat angka desimal.
* **Filter & Pembersihan Baris Fleksibel**: Mendukung mode `autofilter` (filter AND pada kolom kosong) maupun `delete` (hapus baris yang tidak sesuai) melalui `xlwings`.
* **Ekstraksi & Pencocokan Cerdas**: Mengekstrak rincian nomor faktur dari bagian `DAFTAR RINCIAN FAKTUR AKTIF` pada komentar sel dan mencocokkannya dengan data piutang menggunakan toleransi pembulatan rupiah serta normalisasi prefix faktur (`INV/FPAS/`).
* **Write-Back Batch ke Google Sheets**: Memperbarui nilai sisa piutang serta menambahkan status `Lunas` atau `Ttp Byr: <nominal>` pada catatan sel (*cell notes*) Google Sheets secara *batch*.

---

## 🔄 Alur Kerja Sistem

Saat `Jalankan Cek Orderan Gandul.py` dijalankan, sistem akan menyalin `Piutang.xls` ke dalam folder `Dapur/` dan mengeksekusi 6 skrip secara berurutan:

1. **`0_DownloaderData.py`** Mengunduh spreadsheet dari URL yang ada di `config.conf` ke format `.xlsx` (`ORDER Pending <DD-MM-YYYY>_temp.xlsx`), memilih sheet sesuai `url-sn`, dan melakukan sanitasi tabel/tema/header.
2. **`1_CleanerAccAR.py`** Membaca `Piutang.xls`, mencari header secara dinamis, merapikan tanggal dan nominal, lalu menyimpan hasilnya ke `Piutang_clean_temp.xlsx` (sheet `Data Bersih`).
3. **`2_Hapus dan Filter Data.py`** Membuka file `ORDER Pending*.xlsx` menggunakan Microsoft Excel (`xlwings`), menghapus baris dan menyembunyikan kolom sesuai `config.conf`, lalu menerapkan `autofilter` atau `delete`.
4. **`3_Ekstrak Komen.py`** Membaca baris yang terlihat (tidak tersembunyi/terfilter), mengekstrak rincian faktur dari komentar/isi sel pada kolom target, dan menyimpannya ke `Hasil_Ekstrak_Rincian_<url-sn>_temp.xlsx`.
5. **`4_LookupDatas.py`** Mencocokkan `No. Faktur`, `Tgl Faktur`, dan `Nilai Faktur` dengan `Piutang_clean_temp.xlsx`, lalu menambahkan 3 kolom hasil analisis: **`Cek`**, **`Origin Faktur`**, dan **`Origin Sisa`**.
6. **`5_AddPayToSS.py`** (Opsional, dikontrol oleh `wback = Ya`) Mengirim pembaruan nilai sel dan *cell notes* kembali ke Google Sheets secara *batch* berdasarkan pencocokan Timestamp, Nama Sales, dan Customer.

Setelah selesai, file hasil akhir (`ORDER Pending*_temp.xlsx` dan `Hasil_Ekstrak_Rincian*_temp.xlsx`) dipindahkan ke folder utama dengan mengganti akhiran `_temp` menjadi tanggal hari ini (`_<DDMMYY>.xlsx`), dan file sementara di `Dapur/` dibersihkan.

---

## 📁 Struktur Folder & File

Pastikan susunan folder Anda persis seperti di bawah ini:

```text
CekOrderanGandul/
├── Jalankan Cek Orderan Gandul.py    # Skrip utama (Entry point)
├── Piutang.xls                      # File input laporan piutang terbaru
├── ORDER Pending ..._<DDMMYY>.xlsx  # (Output otomatis setelah proses)
├── Hasil_Ekstrak_Rincian_...xlsx    # (Output otomatis setelah proses)
└── Dapur/                           # Folder kerja & seluruh skrip inti
    ├── __init__.py
    ├── config.conf                  # File konfigurasi utama
    ├── credentials.json             # Kunci Service Account Google API
    ├── 0_DownloaderData.py
    ├── 1_CleanerAccAR.py
    ├── 2_Hapus dan Filter Data.py
    ├── 3_Ekstrak Komen.py
    ├── 4_LookupDatas.py
    └── 5_AddPayToSS.py
```

---

## 🛠 Prasyarat & Instalasi

### Prasyarat Sistem

* **Sistem Operasi**: Windows (wajib untuk `xlwings` yang berinteraksi dengan Microsoft Excel).
* **Microsoft Excel**: Terinstal dan aktif.
* **Python**: Versi 3.9 atau lebih baru.

### Instalasi Library Python

Buka terminal / Command Prompt, lalu jalankan perintah berikut:

```bash
pip install pandas numpy openpyxl xlsxwriter requests xlwings gspread python-calamine
```

*(Catatan: `python-calamine` bersifat opsional namun sangat direkomendasikan agar pembacaan file `.xls`/`.xlsx` jauh lebih cepat).*

---

## 🔑 Konfigurasi `credentials.json` (Google API)

File `credentials.json` diperlukan oleh `5_AddPayToSS.py` untuk menulis kembali data ke Google Sheets.

1. Buka [Google Cloud Console](https://console.cloud.google.com/).
2. Buat atau pilih *Project*.
3. Aktifkan **Google Sheets API**.
4. Masuk ke **IAM & Admin → Service Accounts**, buat *Service Account* baru.
5. Buka tab **Keys → Add Key → Create New Key → JSON**, lalu unduh file tersebut.
6. Ubah nama file menjadi `credentials.json` dan letakkan di dalam folder `Dapur/`.
7. **PENTING**: Salin `client_email` yang ada di dalam `credentials.json`, lalu **Share** Google Sheets target Anda ke email tersebut dengan akses **Editor**.

---

## ⚙️ Panduan Lengkap `config.conf`

File `Dapur/config.conf` menggunakan format INI dan terdiri dari dua bagian utama: `[SS]` (Google Sheets) dan `[WINGS]` (Pemrosesan Excel).

### Contoh `config.conf`

```ini
[SS]
url = https://docs.google.com/spreadsheets/d/ID_SPREADSHEET_ANDA/edit#gid=0
url-sn = Tegal
wback = Ya
wback-rep-value = Ya
wback-col = Nominal Nota Belum Lunas
wback-rewrite-val = Ya
wback_ex_to_ss_dt = Tgl Input|Timestamp
wback_ex_to_ss_cust = Toko|Nama dan Kota Customer
wback_ex_to_ss_sales = Nama|Nama Sales

[WINGS]
del = 2:3260
hid = D:G
auto-filter = DSM Approved Date|GM Approved Date|Owner Approved Date
filter-mode = autofilter
val-key = Nominal Nota Belum Lunas
```

### Penjelasan Parameter Bagian `[SS]`

| Parameter | Wajib | Nilai / Format | Penjelasan |
| :--- | :---: | :--- | :--- |
| `url` | Ya | URL Google Sheets | Link lengkap spreadsheet yang akan diunduh & di-update. |
| `url-sn` | Ya | Nama Tab / `gid` | Nama sheet (tab) target, misalnya `Tegal`. Digunakan juga sebagai penamaan file hasil ekstrak. |
| `wback` | Ya | `Ya` / `No` | Mengaktifkan atau menonaktifkan proses *write-back* ke Google Sheets (`5_AddPayToSS.py`). |
| `wback-col` | Ya | Nama Header | Nama kolom target di Google Sheets yang berisi nominal nota & catatan (*comment/note*) rincian faktur. |
| `wback-rep-value` | Tidak | `Ya` / `No` | Jika `Ya`, nilai angka di dalam sel kolom `wback-col` pada Google Sheets akan ditimpa dengan total **Origin Sisa** terbaru. |
| `wback-rewrite-val` | Tidak | `Ya` / `No` | Jika `Ya`, angka `Piutang :` dan nominal masing-masing faktur di dalam teks **catatan sel** (*cell note*) akan ditulis ulang sesuai sisa piutang terbaru. |
| `wback_ex_to_ss_dt` | Tidak | `KolomExcel\|HeaderSS` | Pemetaan nama kolom tanggal input antara file Excel hasil ekstrak dan Google Sheets. Default: `Tgl Input\|Timestamp`. |
| `wback_ex_to_ss_cust` | Tidak | `KolomExcel\|HeaderSS` | Pemetaan nama kolom customer antara Excel dan Google Sheets. Default: `Toko\|Nama dan Kota Customer`. |
| `wback_ex_to_ss_sales` | Tidak | `KolomExcel\|HeaderSS` | Pemetaan nama kolom sales antara Excel dan Google Sheets. Default: `Nama\|Nama Sales`. |

> **Tips Nilai Boolean**: Untuk `wback`, `wback-rep-value`, dan `wback-rewrite-val`, Anda dapat menggunakan `ya`, `yes`, `true`, atau `1` (tidak peka huruf besar/kecil) untuk mengaktifkan fitur.

### Penjelasan Parameter Bagian `[WINGS]`

| Parameter | Wajib | Nilai / Format | Penjelasan |
| :--- | :---: | :--- | :--- |
| `del` | Tidak | Range Baris (mis: `2:3260`) | Menghapus rentang baris lama di Excel sebelum proses filter. Kosongkan jika tidak ingin menghapus baris. |
| `hid` | Tidak | Range Kolom (mis: `D:G`) | Menyembunyikan rentang kolom tertentu agar tampilan lebih rapi. |
| `auto-filter` | Tidak | Dipisah `\|` atau `,` atau `;` | Daftar nama header kolom yang akan difilter untuk mencari **sel kosong** (logika **AND**). Contoh: `DSM Approved Date\|GM Approved Date\|Owner Approved Date`. |
| `filter-mode` | Tidak | `autofilter` / `delete` | **`autofilter`**: Hanya mengaktifkan filter di Excel.<br>**`delete`**: Menghapus permanen baris yang kosong atau tidak memenuhi kondisi filter. |
| `pattern` | Tidak | Pola Glob | *(Opsional)* Pola nama file Excel yang diproses. Default: `ORDER Pending*.xlsx`. |
| `val-key` | Tidak | Nama Header | Penanda referensi kolom nominal pada konfigurasi (default: `Nominal Nota Belum Lunas`). |

---

## 🚀 Cara Menjalankan

1. Letakkan file laporan piutang terbaru dengan nama persis **`Piutang.xls`** di folder utama (sejajar dengan `Jalankan Cek Orderan Gandul.py`).
2. Pastikan **`Dapur/config.conf`** sudah diisi dengan URL Google Sheets dan nama tab (`url-sn`) yang sesuai.
3. Pastikan tidak ada file Excel sementara yang sedang terbuka.
4. Jalankan skrip utama melalui terminal atau *double-click*:

   ```bash
   python "Jalankan Cek Orderan Gandul.py"
   ```
5. Tunggu hingga seluruh tahapan (0 sampai 5) selesai dan muncul pesan:

   ```text
   --> Semua proses selesai dan folder Dapur telah dibersihkan.
   ```
6. Jika `wback = Ya`, tekan `Enter` saat diminta di akhir skrip `5_AddPayToSS.py`.

---

## 📄 Output File

Setelah proses selesai, dua file baru akan muncul di folder utama (dengan `<DDMMYY>` adalah tanggal hari ini):

1. **`ORDER Pending <DD-MM-YYYY>_<DDMMYY>.xlsx`** File hasil unduhan Google Sheets yang sudah dibersihkan dan difilter.
2. **`Hasil_Ekstrak_Rincian_<url-sn>_<DDMMYY>.xlsx`** Berisi hasil ekstraksi rincian faktur beserta 3 kolom hasil pengecekan piutang:
   * **`Cek`**: Status faktur (`Lunas`, `Belum Lunas`, nominal angka *titip bayar/bayar sebagian*, `Cek Nilai`, atau `Tidak Ditemukan`).
   * **`Origin Faktur`**: Nilai faktur asli dari `Piutang.xls`.
   * **`Origin Sisa`**: Sisa piutang terbaru dari `Piutang.xls`.

---

## 🛟 Pemecahan Masalah (Troubleshooting)

* **`File atau folder berikut tidak ditemukan: Piutang.xls`** Pastikan file bernama persis `Piutang.xls` berada di folder utama (bukan di dalam `Dapur/`).
* **`Respons berupa HTML, pastikan akses Google Sheets sudah terbuka`** Pastikan tautan Google Sheets di `url` dapat diakses oleh publik (*Anyone with the link can view*) agar `0_DownloaderData.py` dapat mengunduh file `.xlsx`.
* **`Error: Header tidak ditemukan di ORDER Pending...`** Periksa kembali penulisan nama header pada `auto-filter` di `config.conf`. Pastikan sama persis dengan teks di baris 1 spreadsheet.
* **`Error gagal membuka Google Sheets` pada tahap `5_AddPayToSS.py`** Pastikan `client_email` di `Dapur/credentials.json` sudah diundang sebagai **Editor** pada spreadsheet target, dan `url-sn` sama persis dengan nama tab sheet.
* **Grup Excel tidak ditemukan di SS saat Write-Back** Skrip `5_AddPayToSS.py` sudah mendukung toleransi selisih waktu hingga 2 detik dan penukaran format `DD/MM` ↔ `MM/DD`. Jika masih tidak cocok, periksa log *terdekat di SS* untuk memastikan kesamaan `Nama Sales` dan `Nama dan Kota Customer`.

## 📜 Lisensi

Proyek ini dikembangkan untuk keperluan internal internal perusahaan. Silakan sesuaikan dengan kebutuhan organisasi Anda.

---

* Dikembangkan oleh [ACC-TAX-REIGHTEEN](https://github.com/ACC-TAX-REIGHTEEN)
