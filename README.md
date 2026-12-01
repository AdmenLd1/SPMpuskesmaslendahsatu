# SPM LENSA — UPT Puskesmas Lendah I

Aplikasi monitoring SPM berbasis Google Apps Script dan Google Sheets.

## Fitur versi awal
- Dashboard 12 indikator: target, JML, persentase, grafik capaian, tren bulanan.
- Input/edit realisasi per indikator dan bulan.
- Pengelolaan Analisis dan RTL.
- Database terpisah dari sheet sumber serta log aktivitas.

## Pemasangan
1. Pastikan spreadsheet terhubung memiliki sheet sumber bernama `Sheet1` dengan susunan kolom B:T sesuai workbook SPM 2026: B=NO, C=INDIKATOR, D=TARGET, E:P=Januari–Desember, Q=JML, R=%, S=ANALISA, T=RTL.
2. Buka Extensions → Apps Script pada spreadsheet tersebut.
3. Salin `Code.gs` dan buat file HTML bernama `Index`, lalu salin `Index.html`.
4. Jalankan `setupSPM()` satu kali dan setujui otorisasi.
5. Deploy → New deployment → Web app. Pilih Execute as: Me dan atur akses sesuai kebijakan Puskesmas.

## Migrasi dan perhitungan
- Setup membaca baris 4–15 dari `Sheet1`; sheet sumber tidak dihapus atau ditulis ulang.
- Nama indikator, target, metode, data bulanan, analisa, dan RTL mengikuti workbook sumber.
- JML mengikuti formula/nilai kolom Q: penjumlahan bulan jika sumber memakai formula SUM, referensi bulan Juli untuk formula `=K12`, dan mempertahankan angka tetap jika sumber berisi nilai literal.
- Persentase mengikuti formula/nilai kolom R: dihitung dari JML/target jika sumber memakai formula, dan mempertahankan angka literal jika sumber berisi nilai tetap.
- Sel bulan kosong ditampilkan sebagai belum diisi, bukan angka nol.
- Angka JML/persentase literal tidak otomatis berubah saat nilai bulanan diedit, sesuai perilaku angka literal pada Excel.

## Sheet database
`MASTER_INDIKATOR`, `DATA_BULANAN`, `ANALISIS_RTL`, `LOG_AKTIVITAS`.

Versi awal ini perlu diuji pada salinan spreadsheet terlebih dahulu sebelum digunakan untuk pelaporan resmi.