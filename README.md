# Aplikasi Manajemen Koperasi Sederhana (Delphi 7 + MySQL)

Aplikasi desktop manajemen koperasi berbasis **Borland Delphi 7** dan **MySQL/MariaDB** menggunakan koneksi **ODBC 32-bit**.

## Struktur Folder

```text
aplikasi_manajemen_koperasi_sederhana/
├── assets/          # Gambar desain & dokumentasi visual
├── database/        # File dump SQL (database_aplikasi_koperasi.sql)
├── docs/            # Dokumentasi tambahan
├── src/             # Source code Delphi 7 (.dpr, .pas, .dfm)
├── .gitignore
└── README.md
```

## Fitur Utama

- **Autentikasi Login** terhubung ke tabel `user` di database (`admin` / `123` default).
- **Manajemen Data Master:** Anggota, Petugas Koperasi, Kategori Pinjaman.
- **Transaksi Koperasi:** Simpanan, Pinjaman, Angsuran, Detail Angsuran.
- **Keamanan Query:** Menggunakan `uDbHelper.pas` (`SqlSafeStr`, `SqlSafeDate`, `SqlSafeInt`, `SqlSafeFloat`) yang kompatibel dengan driver ODBC 32-bit.

## Cara Setup

1. **Database:**
   - Jalankan Apache & MySQL di XAMPP.
   - Import `database/database_aplikasi_koperasi.sql` melalui phpMyAdmin atau `mysql`.
2. **ODBC 32-bit (`odbcad32.exe`):**
   - Buat System/User DSN dengan nama: `ODBC_PASCAL_KOPERASI`
   - Server: `localhost`, Port: `3306`, User: `root`, Database: `database_aplikasi_koperasi`.
3. **Jalankan Aplikasi:**
   - Buka `src/Aplikasi_Manajemen_Koperasi.dpr` di Delphi 7 lalu Compile & Run (`F9`).
