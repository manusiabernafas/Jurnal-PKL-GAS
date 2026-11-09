# JurnalPKL: Jurnal & Monitoring PKL/Prakerin SMK (Google Apps Script)

Aplikasi jurnal Praktik Kerja Lapangan untuk SMK: siswa mengisi jurnal harian dari HP, pembimbing DUDI memverifikasi, pokja PKL memantau semuanya dari satu dasbor. Berjalan di Google Apps Script + Google Sheets, tanpa hosting.

## File
- `Code.gs`: logika server (jurnal, rekap kehadiran, verifikasi, nilai, token, data contoh)
- `Index.html`: halaman publik + panel siswa (isi jurnal, riwayat, nilai)
- `Pembimbing.html`: panel pembimbing sekolah & industri (`?page=pembimbing`)
- `Admin.html`: panel pokja PKL (`?page=admin`)
- `Css.html`, `Js.html`: gaya dan fungsi bersama (ikon, format tanggal, label status)
- `appsscript.json`: manifest

## Instalasi
1. Buat spreadsheet baru (https://sheets.new) lalu buka **Ekstensi > Apps Script**.
2. Tempel `Code.gs`. Buat file HTML `Index`, `Pembimbing`, `Admin`, `Css`, `Js` lalu tempel isinya.
3. Di Project Settings centang *Show "appsscript.json"* dan ganti isinya dengan file dari ZIP.
4. Jalankan fungsi `setup` dan berikan izin.
5. (Opsional) Jalankan `buatDataContoh`: 34 siswa, 8 DUDI, 12 pembimbing, ribuan jurnal. PIN siswa `135790`, PIN pembimbing `246810`.
6. **Deploy > New deployment > Web app**: Execute as *Me*, Who has access *Anyone*.

## Alamat
| Halaman | URL |
|---|---|
| Siswa & info program | `<url web app>` |
| Panel pembimbing | `<url web app>?page=pembimbing` |
| Panel pokja PKL | `<url web app>?page=admin` |

## Sheet
- **Pengaturan**: `nama_sekolah`, `alamat`, `program`, `mulai`, `selesai`, `hari_kerja` (1=Senin … 7=Minggu), `jam_standar`, `ketua_pokja`, `kepala_sekolah`, `wa_sekolah`, `batas_revisi_hari`, `kkm`, `password_admin` (wajib diganti).
- **DUDI**: Kode, Nama, Bidang, Alamat, Kota, Kuota, Aktif.
- **Pembimbing**: Kode, Nama, Jenis (Sekolah/Industri), PIN Hash, DUDI, WA, Aktif.
- **Siswa**: NIS, Nama, Kelas, PIN Hash, DUDI, Pembimbing Sekolah, Pembimbing Industri, WA, Status.
- **Jurnal** dan **Nilai**: diisi otomatis oleh sistem.

PIN siswa dan pembimbing dibuat dari panel pokja (ditampilkan sekali), jangan diketik manual ke sheet.

## Aturan pengisian jurnal
- Satu siswa satu jurnal per tanggal. Mengisi tanggal yang sama = memperbaiki jurnal itu.
- Tidak bisa mengisi tanggal yang belum terjadi, di luar periode PKL, atau bukan hari kerja.
- Hanya bisa mundur sebanyak `batas_revisi_hari` (default 7 hari) supaya jurnal tidak dirapel.
- Jurnal berstatus **Diverifikasi** terkunci; jurnal **Revisi** wajib diperbaiki siswa.
- Kehadiran dihitung dari daftar hari kerja, jadi hari yang terlewat tetap terlihat sebagai hari kosong.

## Catatan keamanan
- PIN disimpan sebagai HMAC; token sesi ikut ditandatangani hash PIN sehingga ganti/reset PIN langsung mengakhiri sesi lama.
- Pembimbing hanya bisa melihat, memverifikasi, dan menilai siswa bimbingannya sendiri.
- Nilai akhir hanya bisa diisi pembimbing industri (DUDI).
- Penempatan DUDI mengecek kuota di dalam LockService agar tidak kelebihan peserta.
- Batas percobaan masuk 6 kali per 15 menit, dan ekspor CSV aman dari formula injection.
- Halaman publik hanya memuat profil program dan daftar DUDI, tanpa data pribadi siswa.
