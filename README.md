# EHA Workgroup Monitoring v1.0

Aplikasi awal berbasis GitHub Pages + Google Apps Script + Google Sheets.

## Fitur v1.0
- Login username/PIN dari tab `USERS`.
- Membaca schedule sumber (read-only).
- Filter tanggal dan Shift 1/2/3.
- Drag-and-drop ke 11 kelompok operasional, Istirahat, dan Tidak Hadir.
- Timer istirahat berdasarkan timestamp server; batas 60 menit ditandai merah.
- Pengembalian istirahat dilakukan manual oleh Admin dengan drag ke kelompok tujuan.
- Log aktivitas dan CSV report.
- Polling sinkronisasi antar pengguna setiap 7 detik.

## Struktur schedule sumber yang diasumsikan
- Tab: `REGULER EHA Desember - Januari`
- Baris 1: tanggal; baris 2: nama hari (tidak digunakan oleh parser)
- Baris 3+: data karyawan
- Kolom A: Tim; B: Ops ID; C: Nama; D+: kode shift (1/2/3/OFF)

### PENTING: tanggal awal kolom D
Kode backend mengasumsikan kolom D adalah tanggal `2026-12-21`, sesuai tanggal pertama yang tampak pada screenshot dan konteks percakapan. **Verifikasi nilai ini sebelum digunakan.** Jika kolom D mewakili tanggal lain, ubah Script Property `SCHEDULE_START_DATE`.

Jika kolom jadwal tidak berurutan satu hari per kolom, parser perlu disesuaikan.

## Instalasi backend
1. Buka https://script.google.com/ dan buat project baru.
2. Salin isi `Code.gs` ke editor.
3. Buka Project Settings > Script Properties, tambahkan:
   - `SOURCE_SPREADSHEET_ID` = `1DTMtolrj7QnxdVukrfKkPDzu6TUe2zTbmx2iTfOlDcU`
   - `SOURCE_SHEET_NAME` = `REGULER EHA Desember - Januari`
   - `SCHEDULE_START_DATE` = `2026-12-21` (verifikasi)
   - `ADMIN_USERNAME` = username owner yang diinginkan
   - `ADMIN_PIN` = PIN awal yang kuat (jangan gunakan PIN contoh)
   - `OPS_SPREADSHEET_ID` = boleh dikosongkan; database operasional akan dibuat otomatis.
4. Jalankan fungsi `setupDatabase()` dari editor dan berikan izin akses.
5. Buka Execution log untuk melihat URL database operasional yang dibuat.
6. Tab `USERS` otomatis dibuat dengan akun OWNER awal. Tambahkan akun PIC/Admin lain pada tab `USERS` dengan format:
   - username
   - pinHash = SHA-256 dari PIN (hash dapat dibuat menggunakan fungsi `makePinHash` jika ditambahkan; untuk v1, gunakan helper di editor atau minta dibuatkan generator hash)
   - role = `SPV` atau `PIC`
   - active = `TRUE`
7. Deploy > New deployment > Web app:
   - Execute as: Me
   - Who has access: Anyone (atau opsi organisasi yang tersedia dan sesuai kebijakan perusahaan).
8. Salin URL `/exec` hasil deployment.

## Instalasi frontend
1. Buka `index.html`.
2. Ganti `PASTE_APPS_SCRIPT_WEB_APP_URL_HERE` dengan URL `/exec`.
3. Buat repository GitHub `eha-workgroup-monitoring`.
4. Upload `index.html` ke root repository.
5. Settings > Pages > Deploy from branch > `main` > `/root`.
6. Buka URL GitHub Pages.

## Keamanan dan batasan awal
- Data schedule sumber hanya dibaca, tidak diedit.
- Database operasional dibuat terpisah.
- API memakai login PIN dan token sesi. Karena Apps Script Web App dapat perlu diakses publik agar GitHub Pages dapat memanggilnya, pilih akses paling terbatas yang masih dapat dipakai organisasi. Jangan masukkan data sensitif yang tidak diperlukan.
- Untuk penggunaan produksi perusahaan, minta persetujuan IT/InfoSec. Pertimbangkan pembatasan domain, akun Google Workspace, dan audit akses.
- Polling 7 detik adalah sinkronisasi mendekati real-time, bukan WebSocket.
- Browser harus online agar perubahan dapat disimpan.
- Satu baris per karyawan pada schedule diasumsikan memiliki Ops ID unik.
- Untuk mencegah dua pengguna menimpa perubahan bersamaan, backend menggunakan Script Lock saat menyimpan.
- Alert timer dihitung dari waktu mulai yang tersimpan; halaman perlu tetap terbuka agar alert visual terlihat.
- Versi ini merupakan starter v1.0 dan perlu diuji pada salinan schedule sebelum dipakai operasional.

## Jam shift
- Shift 1: 08.00–17.00
- Shift 2: 15.00–00.00
- Shift 3: 23.00–08.00

Waktu disimpan sebagai timestamp; shift 3 menggunakan tanggal mulai shift yang dipilih.
