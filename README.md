# Monitoring BPS Kabupaten/Kota se-NTT

Dashboard monitoring yang menarik data dari **WebAPI BPS** setiap pagi, lalu menampilkannya di Google Sheets
dan sebagai halaman web (Google Apps Script). Mencakup 22 kabupaten/kota di Nusa Tenggara Timur.

## Fitur
- **Rekap**: jumlah Publikasi, BRS (Indonesia/Inggris), Berita Kegiatan, Tabel Statis, Tabel Dinamis, dan Infografis per kab/kota.
- **Per Bulan**: kalender data baru per tanggal, daftar judul yang baru ditambahkan, dan 5 data terbaru.
- Pembaruan otomatis setiap pagi (sekitar 07.00 WITA) dan saat spreadsheet dibuka.
- Penarikan data dengan percobaan ulang dan sambungan otomatis untuk menghindari batas waktu Apps Script.

## Struktur
| File | Fungsi |
|---|---|
| `src/Kode.gs` | Penarikan data API, perhitungan, tabel Rekap, jadwal harian |
| `src/Bulanan.gs` | Pencatatan data baru ke sheet "Riwayat Update" dan data halaman Per Bulan |
| `src/cek_data.gs` | Menu "Monitoring BPS" untuk memeriksa daftar data per kab/kota |
| `src/Web.gs` | Aplikasi web dan menu "Buka Dashboard" |
| `src/Index.html` | Tampilan dashboard |
| `docs/` | Contoh tampilan (memakai data contoh) |

## Cara memasang
1. Buat Google Sheet baru, lalu buka **Ekstensi > Apps Script**.
2. Salin setiap file di `src/` ke project (file `.gs` sebagai Skrip, `Index.html` sebagai HTML dengan nama `Index`).
3. Di **Setelan Project > Properti Skrip**, tambahkan `BPS_KEY` berisi kunci API dari <https://webapi.bps.go.id/developer/>.
4. Jalankan `mulai`, lalu `siapkanBulanan` (izinkan akses saat diminta).
5. Untuk dashboard web: **Terapkan > Deployment baru > Aplikasi web** (akses: hanya saya), lalu isi `URL_WEB` di `Web.gs`.

## Keamanan
- **Jangan menyimpan kunci API di kode atau repository.** Kunci hanya di Properti Skrip.
- `URL_WEB` dikosongkan di repository. Isi hanya di project Apps Script Anda.

## Keterbatasan yang diketahui
- API tidak mengirim seluruh arsip BRS (beberapa wilayah 0). Kolom BRS di Rekap memakai angka rekap 01/11/2026 ditambah rilis baru dari API.
- Tabel Dinamis dan Infografis tidak punya tanggal rilis, jadi dicatat pada tanggal pertama kali terdeteksi.
- Riwayat "Per Bulan" terbentuk sejak pencatatan dimulai.
