# WorksheetPro

Kalkulator usaha dan spreadsheet sederhana berbahasa Indonesia. Semua perhitungan berjalan di browser tanpa akun, backend, API berbayar, atau dependensi.

## Fitur

- Lembar transaksi yang bisa diedit, dengan ringkasan pemasukan, pengeluaran, laba, dan margin; tersimpan otomatis di browser.
- Kalkulator laba-rugi dengan estimasi pajak dan saran berdasarkan angka yang dimasukkan.
- Kalkulator persentase, perubahan, diskon, pajak, markup, dan margin.
- Kalkulator aritmatika dasar, ekspor/impor lembar JSON, serta unduhan transaksi dan laporan sebagai CSV, PDF, atau Excel (.xlsx).
- Tata letak responsif untuk desktop dan perangkat seluler.

## Menjalankan

Buka `index.html` di browser. Data transaksi disimpan hanya di `localStorage` perangkat; file JSON dapat digunakan sebagai cadangan atau dipindahkan secara manual. PDF dan Excel dibuat langsung di browser tanpa mengirim data atau memerlukan layanan tambahan. Untuk menerbitkan lewat GitHub Pages, pilih branch `main` dan folder root (`/`) di **Settings → Pages**. Tidak diperlukan proses build.