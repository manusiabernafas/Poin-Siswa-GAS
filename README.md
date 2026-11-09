# SiPoin: Poin Pelanggaran & Prestasi Siswa (Google Apps Script)

Aplikasi poin tata tertib untuk SMP, SMA, SMK, dan madrasah. Guru mencatat pelanggaran/prestasi dalam hitungan detik, orang tua bisa memantau sendiri, dan kesiswaan punya rekap serta surat panggilan siap cetak. Berjalan di Google Apps Script + Google Sheets, tanpa hosting.

## File
- `Code.gs`: logika server (poin, tingkat pembinaan, token, panel guru & kesiswaan, data contoh)
- `Index.html`: halaman orang tua (cek poin, tata tertib, tingkat pembinaan)
- `Guru.html`: panel guru (`?page=guru`)
- `Admin.html`: panel kesiswaan & BK (`?page=admin`)
- `Css.html`, `Js.html`: gaya dan fungsi bersama (ikon, format tanggal, lencana)
- `appsscript.json`: manifest

## Instalasi
1. Buat spreadsheet baru (https://sheets.new) lalu buka **Ekstensi > Apps Script**.
2. Tempel `Code.gs`. Buat file HTML `Index`, `Guru`, `Admin`, `Css`, `Js` lalu tempel isinya.
3. Di Project Settings centang *Show "appsscript.json"* dan ganti isinya dengan file dari ZIP.
4. Jalankan fungsi `setup` dan berikan izin.
5. (Opsional) Jalankan `buatDataContoh`: 144 siswa, 19 aturan, 9 guru, ratusan catatan. PIN guru contoh `246810`.
6. **Deploy > New deployment > Web app**: Execute as *Me*, Who has access *Anyone*.

## Alamat
| Halaman | URL |
|---|---|
| Orang tua (cek poin) | `<url web app>` |
| Langsung isi NIS | `<url web app>?nis=14230` |
| Panel guru | `<url web app>?page=guru` |
| Panel kesiswaan & BK | `<url web app>?page=admin` |

## Sheet
- **Pengaturan**: `nama_sekolah`, `alamat`, `tahun_ajaran`, `semester`, `kepala_sekolah`, `guru_bk`, `wa_sekolah`, `batas_1`–`batas_4`, `sanksi_1`–`sanksi_4`, `password_admin` (wajib diganti).
- **Siswa**: NIS, Nama, Kelas, Tanggal Lahir (YYYY-MM-DD, dipakai orang tua untuk cek), WA Orang Tua, Status (Aktif/Lulus/Pindah).
- **Aturan**: Kode, Jenis (Pelanggaran/Prestasi), Nama, Kategori, Poin, Aktif.
- **Petugas**: Kode, Nama, Jabatan, PIN Hash, Wali Kelas, Aktif. PIN dibuat lewat panel kesiswaan, jangan diketik manual.
- **Catatan**: diisi otomatis oleh sistem.

## Cara kerja poin
`Total = poin pelanggaran - poin prestasi` (minimal 0). Tingkat pembinaan ditentukan empat batas di Pengaturan, misalnya 25 / 50 / 75 / 100 dengan sanksi masing-masing. Tombol **Mulai semester baru** mengubah semua catatan aktif menjadi arsip: poin kembali 0, riwayat tetap bisa dibaca orang tua.

## Catatan keamanan
- Orang tua hanya bisa membuka data anak yang NIS + tanggal lahirnya cocok, maksimal 6 percobaan per 15 menit.
- Nomor WhatsApp orang tua dan data siswa lain tidak pernah dikirim ke halaman publik.
- Poin diambil dari sheet Aturan, bukan dari browser; pencatatan memakai LockService dan penangkal input dobel.
- PIN guru disimpan sebagai HMAC. Ganti atau reset PIN otomatis membatalkan sesi lama; begitu pula ganti `password_admin`.
- Guru hanya bisa membatalkan catatannya sendiri maksimal 24 jam. Setelah itu lewat kesiswaan.
- Jangan bagikan link spreadsheet ke guru; cukup berikan URL web app.
