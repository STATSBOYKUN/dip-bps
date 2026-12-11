# SPKRT 2027 Bulk Excel & Explorer

Chrome Extension untuk menarik data tabel dari dashboard **SPKRT 2027** (`dip.bps.go.id/dashboard/skprt2027`) sekaligus **status dokumen dari FASIH-SM** (`fasih-sm.bps.go.id`)—termasuk `Open`, `Draft`, `Submit`, `Reject`, dan `Selesai/Disetujui`, serta **rumah tangga baru / tambahan** di luar prelist awal—ke file Excel (`.xlsx`) maupun arsip `.zip` secara sekaligus lintas level wilayah.

## Latar Belakang

Pada dashboard DIP bawaan, unduhan Excel hanya mengambil satu level wilayah aktif dan belum menampilkan dokumen yang masih berstatus `Open`, `Draft`, `Submit`, atau `Reject` di FASIH-SM (serta rumah tangga tambahan hasil pemutakhiran di lapangan).

Extension ini membaca definisi tab, tabel, dan filter dari dashboard DIP menggunakan sesi login browser Anda sendiri, lalu opsional menggabungkannya dengan data FASIH-SM dan daftar alokasi petugas ke satu workbook `.xlsx` multi-sheet atau arsip `.zip`.

## Apa Saja yang Bisa Dilakukan

- **Bulk Download Lintas Level & Multi-Tabel**: Unduh sekaligus data level Provinsi, Kab/Kota, Kecamatan, Desa, SLS (`codeLen=16`), serta daftar rincian rumah tangga (`/api/generic/table-data`). Beberapa tabel dalam satu tab dapat dicentang dan diekspor sekaligus.
- **Integrasi Status FASIH-SM (`Open`, `Draft`, `Submit`, `Reject`, `Selesai/Disetujui`)**:
  - Mendeteksi status login `fasih-sm.bps.go.id` dari sesi Chrome Anda (indikator ringkas `DIP` & `FASIH` di bagian atas panel, dengan rincian akun di **Setelan** dan **Popup**).
  - Mendukung pemilihan **lebih dari satu survei** FASIH-SM sekaligus serta pencocokan otomatis terhadap tab DIP yang sedang dibuka, lengkap dengan **peringatan otomatis** jika ada ketidaksesuaian nama survei, tahap, triwulan, atau cakupan wilayah.
  - Tetap menampilkan **rumah tangga baru / tambahan** maupun target prelist utama, serta memecah tarikan secara otomatis per kecamatan apabila data berjumlah besar.
- **Penamaan Sheet, Kolom & File yang Rapi**:
  - Menggunakan nama yang mudah dibaca tanpa kode awalan teknis: `Kab-Kota`, `Kecamatan`, `Desa`, `SLS`, `Daftar Ruta`, `Daftar FASIH`, `Progres PCL`, `Progres PML`, dan `Info Filter` (dengan penyesuaian otomatis `<= 31` karakter saat mengekspor multi-tabel).
  - Format output fleksibel: 1 file `.xlsx` multi-sheet atau arsip `.zip` (pisah per Tabel, per Level Wilayah, per Kab/Kota, atau per Kecamatan).
- **Alokasi Petugas & Rekap `Progres PCL` / `Progres PML`**: Unggah file alokasi petugas per `id_sls` untuk menyisipkan kolom PML/PCL ke sheet SLS, `Daftar Ruta`, dan `Daftar FASIH`, sekaligus membentuk rekap progres per PCL dan PML beserta rincian status FASIH-SM.
- **Tab Monitor 3-Mode & Preset 1-Klik**:
  - **Wilayah**: Cari SLS/desa/petugas, saring wilayah yang belum 100%, serta tampilkan gabungan kolom FASIH-SM (`Total FASIH`, `Open`, `Draft`, `Submit`, `Reject`, `Selesai/Disetujui`).
  - **Daftar Baris**: Cari dan ekspor langsung baris rumah tangga dari tabel terpaginasi.
  - **FASIH-SM**: Pantau daftar dokumen berdasarkan status (`Open`/`Draft`/`Submit`/`Reject`/`Selesai/Disetujui`), cakupan (Target Prelist vs Tambahan), survei, PML, PCL, serta jumlah error dan catatan.
- **Tour Interaktif (`? Tour`) & Pengaturan Sederhana**: Panduan interaktif langkah demi langkah dari tab **Export** hingga **Setelan**, termasuk pengingat **Catatan Penggunaan** yang wajar.

## Tampilan

### Panel Export, Koneksi FASIH-SM & Alokasi Petugas
![Panel Export dan Koneksi FASIH-SM](docs/screenshots/01-bulk-export.png)

### Tab Monitor Wilayah & Gabungan Status FASIH-SM
![Tab Monitor Wilayah dan Filter Petugas](docs/screenshots/02-cari-monitor.png)

### Tab Monitor Khusus FASIH-SM (`Open`, `Draft`, `Submit`, `Reject`)
![Tab Monitor FASIH-SM](docs/screenshots/05-fasih-monitor.png)

### Panduan Interaktif (`Tour`)
![Panduan Interaktif di Panel](docs/screenshots/03-guided-tour.png)

### Tab Setelan & Catatan Penggunaan Wajar
![Tab Setelan dan Catatan Penggunaan](docs/screenshots/06-setelan-catatan.png)

### Contoh Hasil Sheet `Progres PCL` & `Daftar FASIH`
![Contoh Hasil Sheet Excel](docs/screenshots/04-excel-preview.png)

## Cara Memasang di Chrome

Anda tidak perlu menginstal Node.js untuk langsung memakai extension ini; folder `extension/` di repositori sudah siap dimuat.

1. Unduh atau clone repositori ini (untuk fitur koneksi FASIH-SM, pastikan berada pada folder build `extension/` terbaru).
2. Buka Google Chrome, lalu ketik `chrome://extensions/` di address bar.
3. Aktifkan **Developer mode** di pojok kanan atas.
4. Klik **Load unpacked** dan pilih folder `extension/` di dalam repositori ini.
5. Login ke **`https://dip.bps.go.id/dashboard/skprt2027`**. Jika ingin menarik status Open/Draft/Submit/Reject dari FASIH-SM, pastikan juga sudah login ke **`https://fasih-sm.bps.go.id`** pada browser Chrome yang sama (atau klik indikator **FASIH** / tombol **Login FASIH-SM** di extension).
6. Klik tombol **SPKRT Bulk Excel** di pojok kanan bawah halaman dashboard (atau klik tombol **Bulk Excel** saat membuka modal *Lihat detail*).

## Cara Pakai Alokasi Petugas

1. Di tab **Export**, klik **Template** pada bagian *Alokasi Petugas* untuk mengunduh template `.xlsx`.
2. Isi sheet alokasi dengan kolom wajib `id_sls` (16 digit, format Teks), `pml`, dan `pcl`. Kolom seperti kontak, email, dan keterangan bersifat opsional.
3. Klik **Upload** dan pilih file tersebut. Data alokasi disimpan secara lokal di browser Anda sehingga tidak perlu diunggah ulang setiap kali membuka dashboard.
4. Lakukan ekspor seperti biasa (centang level `SLS`, *Sertakan Daftar Rumah Tangga*, dan/atau *Koneksi FASIH-SM*). Workbook hasil ekspor otomatis memuat sheet `Progres PCL` dan `Progres PML`.

> Catatan: Parser alokasi membaca variasi umum nama kolom (`id sls`, `kode_sls`, `ppl`, `no_hp_pcl`, dll.) serta hasil formula Excel pada kolom `id_sls`.

## Catatan Penggunaan Wajar

Gunakan extension ini secara wajar dan bijak. Meskipun mempermudah penggabungan data ke Excel, proses penarikan tetap mengirimkan permintaan ke server **DIP BPS** dan **FASIH-SM**.

- Hindari menarik data berulang kali dalam jeda waktu singkat saat tidak diperlukan; manfaatkan cache sesi yang sudah termuat di panel **Monitor** atau *Tarik Ulang* seperlunya saja.
- Hindari menaikkan kecepatan penarikan terlalu tinggi atau menarik banyak tabel sekaligus pada jam sibuk agar terhindar dari pembatasan akses sementara dari server.

## Pengembangan & Pengujian

Jika ingin memodifikasi kode sumber di `src/` lalu membangun ulang ke `extension/`:

```bash
npm install
npm test      # Menjalankan unit test dengan fixture simulasi DIP & FASIH-SM
npm run build # Menghasilkan bundle extension siap pakai di folder extension/
```

Struktur utama kode:
- `src/manifest.json` — konfigurasi Manifest V3 (termasuk izin `cookies` & `declarativeNetRequestWithHostAccess` untuk koneksi ke `fasih-sm.bps.go.id`).
- `src/background.js` — service worker jembatan permintaan ke `fasih-sm.bps.go.id` serta pengelolaan header/XSRF dan deteksi sesi SSO/WAF.
- `src/page-hook.js` — observer pasif di `MAIN` world untuk menyinkronkan tab dan filter aktif dari halaman DIP.
- `src/content.js` — Shadow DOM drawer, tab UI (`Export`, `Monitor`, `Preset`, `Setelan`), serta tour interaktif.
- `src/popup.html` & `src/popup.js` — popup ekstensi dengan status sesi DIP BPS & FASIH-SM serta pintasan buka/login.
- `src/lib/api-client.js` & `src/lib/fasih-client.js` — client API DIP BPS, client FASIH-SM, dan `QueueRunner` (rate-limiting, jeda, retry, backoff HTTP 429).
- `src/lib/schema-discoverer.js` & `src/lib/crawler.js` — pembacaan layout, filter berantai, label tabel ramah pembaca, serta penarikan rekursif & paginasi.
- `src/lib/fasih-crawler.js` — pencocokan survei multi-survei, deteksi peringatan ketidaksesuaian, pemecahan request `>= 950`, agregasi wilayah, dan resolusi petugas.
- `src/lib/officer-allocation.js` — generator template, parser alokasi, dan agregasi `Progres PCL` / `Progres PML`.
- `src/lib/excel-builder.js` — penyusun `.xlsx` (ExcelJS) dan arsip `.zip` (JSZip) dengan nama sheet, kolom, dan file yang mudah dibaca.

## Privasi & Keamanan

Seluruh proses penarikan API ke `dip.bps.go.id` dan `fasih-sm.bps.go.id`, parsing file alokasi, serta penyusunan file Excel/ZIP berjalan sepenuhnya di browser lokal Anda menggunakan cookie sesi login Anda sendiri. Extension tidak mengirimkan data ke server pihak ketiga mana pun.

## Catatan

Proyek ini adalah alat bantu independen untuk mempermudah rekapitulasi dan pemantauan kerja di browser, bukan produk atau extension resmi dari pengembang DIP, FASIH-SM, maupun BPS. Gunakan sesuai kewenangan akun masing-masing.

## Lisensi

Dirilis di bawah lisensi [MIT](LICENSE).
