# Si-Vadex: Sistem Validasi Duplikat Excel

**Si-Vadex** adalah aplikasi desktop berbasis Python yang dirancang khusus untuk membantu petugas pengolahan data Badan Pusat Statistik dalam mendeteksi dan mengelola data duplikat pada file Excel hasil pendataan Sensus Ekonomi. Aplikasi ini menggabungkan logika pencarian string yang fleksibel menggunaakan *fuzzy matching* dengan antarmuka yang intuitif.

---

## 🚀 Fitur Utama

* **Auto-Detection on Load**: Begitu file dibuka, sistem otomatis mendeteksi baris dengan kesamaan 100% pada kombinasi Nama dan Alamat Usaha.
* **Fuzzy String Matching**: Menggunakan algoritma `rapidfuzz` untuk mencari kemiripan teks (misal: "PT. Maju Jaya" vs "Maju Jaya, PT") dengan sensitivitas yang dapat diatur via slider.
* **Multi-Tab Validation System**:
    * **Pencarian Utama**: Fitur *live-search* untuk filter cepat berdasarkan kata kunci apa pun secara real-time.
    * **Duplikat Nama & Alamat**: Pencarian berbasis kemiripan teks menggunakan logika Fuzzy.
    * **Duplikat Pemilik**: Deteksi otomatis nama pemilik yang berada di dalam tanda kurung `()` atau `<>`.
* **Direct Excel Marking**: Menandai baris duplikat dengan warna font merah langsung ke file `.xlsx` asli pada kolom ID, Nama, dan Alamat.
* **Interactive UI**: Highlighting otomatis (zebra striping & group color) untuk membedakan kelompok antar data yang mirip.

---

### 📂 Variabel & Struktur Kolom

Aplikasi ini dirancang untuk bekerja dengan standar kolom berikut:
1.  `idsbr`
2.  `nama_usaha`
3.  `alamat_usaha`
4.  `nmdesa`
5.  `nmkec`

---

### 📖 Cara Penggunaan (Windows)

1. Pastikan [Python](https://www.python.org/downloads/) sudah terinstal di komputer.
2. Download/Clone folder ini.
3. Klik dua kali pada file `run_sivadex.bat`. 
   *(Sistem akan otomatis menjalankan aplikasi).*
4.  **Langkah Operasional**:
    * Klik tombol `Load Excel` untuk mengimpor file Excel.
    * Gunakan tab `Duplikat Nama Usaha` atau `Duplikat Alamat Usaha` untuk mencari data mirip.
    * Sesuaikan Slider Sensitivitas (disarankan 90%) lalu klik `Cari`.
    * Pilih baris yang dianggap duplikat (Gunakan Ctrl + Klik untuk memilih banyak baris).
    * Klik tombol `Tandai Merah` untuk menandai baris duplikat (ini akan mengubah text color pada baris menjadi merah pada kolom `idsbr`, `nama_usaha`, dan `alamat usaha`.)
    * Klik tombol `Simpan Perubahan` untuk menerapkan tanda merah langsung ke file Excel asli.
    **Peringatan**: Selalu buat backup file Excel Anda sebelum melakukan proses `Simpan Perubahan` untuk menghindari kehilangan data atau kesalahan penandaan.

---

## ⚖️ Lisensi & Etika Data

Proyek ini dikembangkan untuk mendukung integritas data statistik nasional. Pengguna diwajibkan untuk:
* Hanya menjalankan program ini di komputer lokal (offline).
* Menjaga kerahasiaan data sesuai dengan **UU No. 16 Tahun 1997 tentang Statistik**.
* Dilarang keras menyebarluaskan data mentah Sensus Ekonomi kepada pihak yang tidak berwenang atau publik.



