# Haruman Property: satu web, satu akun

1. Cadangkan spreadsheet pengajuan (File > Buat salinan).
2. Buka spreadsheet itu > Extensions > Apps Script. Ganti isi Code.gs dengan Code.gs ini, lalu Deploy > Manage deployments > Edit > New version.
   Sheet Gudang, Barang, Transaksi, Pekerjaan, dan Progres dibuat otomatis.
3. URL Web App lama sudah terpasang di index.html. Ganti hanya jika Anda membuat deployment baru.
4. Upload seluruh isi folder ke GitHub Pages. Versi web lama tidak bisa dipakai lagi dengan backend baru.
5. Ganti password bawaan (admin123, mgr123, staff123, log123) jika masih dipakai.

## Susun sheet otomatis
Berjalan sendiri pada akses pertama setelah daftar kolom di Code.gs berubah. Manual: menu Haruman > Susun sheet otomatis (muat ulang spreadsheet dulu).

## Progres unit rumah
Upload juga progres-unit.js bersama index.html. Upload juga glass.css dan contoh-RAB-upah.xlsx. Manager menambah unit dan tipe (upload Excel RAB); staff mengisi progres mingguan.
