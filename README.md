# SPKRT 2027 Bulk Excel & Explorer

Chrome Extension untuk menarik data tabel dari dashboard **SPKRT 2027** (`dip.bps.go.id/dashboard/skprt2027`) ke Excel secara sekaligus lintas level wilayah—mulai dari Provinsi, Kab/Kota, Kecamatan, Desa/Kelurahan, SLS, hingga Daftar Rumah Tangga—tanpa perlu membuka dan mengunduh satu per satu di setiap tingkatan drilldown.

## Latar Belakang

Pada dashboard bawaan, unduhan Excel hanya mengambil data untuk satu parent wilayah yang sedang aktif di layar. Jika butuh rekap seluruh Kecamatan, Desa, dan SLS dalam satu Kab/Kota (atau beberapa Kab/Kota sekaligus), proses klik dan unduhnya harus diulang berkali-kali.

Extension ini membaca definisi tab, tabel, dan filter langsung dari API dashboard yang sedang Anda buka menggunakan sesi login browser Anda sendiri, lalu menyusunnya ke satu workbook `.xlsx` multi-sheet atau arsip `.zip`.

## Apa Saja yang Bisa Dilakukan

- **Bulk Download Lintas Level & Batch Export**: Unduh sekaligus data level Provinsi, Kab/Kota, Kecamatan, Desa, SLS (termasuk parameter `codeLen=16`), serta daftar rincian rumah tangga/dokumen yang terpaginasi (`/api/generic/table-data`). Beberapa tabel dalam satu tab bisa dicentang dan diekspor sekaligus.
- **Format Output Fleksibel**:
  - 1 file `.xlsx` multi-sheet (`Kab_Kota`, `Kecamatan`, `Desa`, `SLS`, `Daftar_Ruta`, `Info_Filter`).
  - Arsip `.zip` yang dipisah per tabel, per level wilayah, per Kab/Kota, atau per Kecamatan.
- **Alokasi Petugas & Rekap Progres (`Progress_PCL` / `Progress_PML`)**: Unduh template alokasi petugas, isi daftar PML/PCL per `id_sls`, lalu unggah kembali. Setiap ekspor akan otomatis menyisipkan kolom petugas di sheet SLS/Daftar Baris serta membuat sheet rekap progres per PCL dan PML.
- **Pemformatan Excel Siap Olah**: Kolom kode wilayah (termasuk kode SLS 16 digit) disimpan sebagai teks (`@`) agar tidak berubah menjadi notasi ilmiah, dilengkapi kolom kode & nama induk, header bertingkat, persentase otomatis, serta baris `TOTAL` berformula `SUM`.
- **Tab Monitor & Preset 1-Klik**: Muat data ke panel untuk mencari kode SLS/KRT, menyaring wilayah yang belum 100%, memfilter menurut nama PML/PCL, serta menyimpan preset ekspor rutin.
- **Tour Interaktif (`? Tour`)**: Panduan singkat langsung di dalam panel yang menyorot tiap bagian fitur tanpa memenuhi layar dengan teks penjelasan.

## Tampilan

### Panel Export & Alokasi Petugas
![Panel Export dan Alokasi Petugas](docs/screenshots/01-bulk-export.png)

### Tab Monitor & Filter PML/PCL
![Tab Monitor dan Filter Petugas](docs/screenshots/02-cari-monitor.png)

### Panduan Interaktif (Tour)
![Panduan Interaktif di Panel](docs/screenshots/03-guided-tour.png)

### Contoh Hasil Sheet `Progress_PCL` & `SLS`
![Contoh Hasil Sheet Excel](docs/screenshots/04-excel-preview.png)

## Cara Memasang di Chrome

Anda tidak perlu menginstal Node.js untuk langsung memakai extension ini; folder `extension/` di repositori sudah siap dimuat.

1. Unduh atau clone repositori ini.
2. Buka Google Chrome, lalu ketik `chrome://extensions/` di address bar.
3. Aktifkan **Developer mode** di pojok kanan atas.
4. Klik **Load unpacked** dan pilih folder `extension/` di dalam repositori ini.
5. Buka dan login ke `https://dip.bps.go.id/dashboard/skprt2027`.
6. Klik tombol **SPKRT Bulk Excel** di pojok kanan bawah (atau klik tombol **Bulk Excel** saat membuka modal *Lihat detail*).

## Cara Pakai Alokasi Petugas

1. Di tab **Export**, klik **Template** pada bagian *Alokasi Petugas* untuk mengunduh `Template_Alokasi_Petugas_SPKRT2027.xlsx`.
2. Isi sheet `Alokasi_Petugas`. Kolom wajib adalah `id_sls` (16 digit, format Teks), `pml`, dan `pcl`. Kolom seperti `kontak_pml`, `kontak_pcl`, `email_pml`, `email_pcl`, dan `keterangan` bersifat opsional.
3. Klik **Upload** dan pilih file tersebut. Data alokasi disimpan di `chrome.storage.local` browser Anda sehingga tidak perlu diunggah ulang setiap kali membuka tab.
4. Lakukan unduhan Excel seperti biasa (centang level `SLS` dan/atau *Sertakan Daftar Baris*). Workbook hasil ekspor otomatis memuat sheet `Progress_PCL` dan `Progress_PML`.

> Catatan: Parser cukup fleksibel terhadap variasi huruf besar/kecil maupun nama header umum (`id sls`, `kode_sls`, `ppl`, `no_hp_pcl`, dll.), serta mampu membaca nilai hasil rumus Excel pada sel `id_sls`.

## Pengembangan & Pengujian

Jika ingin memodifikasi kode sumber di `src/` lalu membangun ulang ke `extension/`:

```bash
npm install
npm test      # Menjalankan unit test dengan fixture simulasi
npm run build # Menghasilkan bundle extension siap pakai di folder extension/
```

Struktur utama kode:
- `src/manifest.json` — konfigurasi Manifest V3.
- `src/page-hook.js` — observer pasif di `MAIN` world untuk menyinkronkan tab dan filter aktif dari halaman.
- `src/content.js` — Shadow DOM drawer, tab UI, modal quick button, dan tour interaktif.
- `src/lib/api-client.js` — client API dan `QueueRunner` (concurrency, jeda request, pause/cancel, retry).
- `src/lib/schema-discoverer.js` — pembacaan layout, widget tabel, dan filter berantai.
- `src/lib/crawler.js` — penarikan rekursif `map-explorer` dan paginasi `table-data`.
- `src/lib/officer-allocation.js` — generator template, parser alokasi, dan agregasi `Progress_PCL`/`Progress_PML`.
- `src/lib/excel-builder.js` — penyusun `.xlsx` (ExcelJS) dan arsip `.zip` (JSZip).

## Privasi & Keamanan

Seluruh proses penarikan API, parsing file alokasi, dan penyusunan Excel berjalan sepenuhnya di browser lokal Anda menggunakan cookie sesi login yang sudah ada di `dip.bps.go.id`. Extension tidak mengirim data ke server eksternal mana pun.

## Catatan

Proyek ini adalah alat bantu independen untuk mempermudah rekapitulasi dan pemantauan kerja di browser, bukan produk atau extension resmi dari pengembang DIP maupun BPS. Gunakan sesuai kewenangan akun masing-masing.

## Lisensi

Dirilis di bawah lisensi [MIT](LICENSE).
