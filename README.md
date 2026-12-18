# ORDERDESAIN Mobile — Android

Aplikasi Android React Native + Expo untuk ORDERDESAIN. Spreadsheet Google tetap menjadi database utama; aplikasi berkomunikasi melalui JSON API Google Apps Script.

## Fitur versi awal

- Login admin tunggal dan pembuatan password pertama.
- Dashboard ringkasan order, tagihan, pembayaran, piutang, dan status pengerjaan.
- Daftar order, pencarian/filter, detail, tambah, edit, arsip.
- Detail item order dan perhitungan total otomatis.
- Data pelanggan dan riwayat order.
- Catat pembayaran, riwayat pembayaran, dan void transaksi.
- Daftar invoice, membuat/memastikan ID invoice, dan membagikan rincian invoice.
- Rekap bulanan dan pengaturan usaha (read-only dari sheet Pengaturan).
- Token admin disimpan menggunakan Android SecureStore.

## Penting: aplikasi ini belum berupa APK terkompilasi

Folder ini adalah source project siap dibangun. APK perlu dibuat melalui EAS Build atau Android build environment setelah URL Apps Script dipasang. ChatGPT tidak memiliki akses ke spreadsheet atau akun Google milik Anda, jadi deployment dan pengujian koneksi ke spreadsheet harus dilakukan dari akun Anda.

## A. Persiapkan Apps Script yang sudah ada

Gunakan project Apps Script yang terhubung ke spreadsheet ORDERDESAIN yang sama. Jangan buat spreadsheet baru.

1. Pastikan file `Setup.gs` dan `WebApi.gs` asli sudah ada dan berjalan.
2. Tambahkan file script baru bernama `Auth.gs`, lalu salin isi `apps-script/Auth.gs`.
3. Tambahkan file script baru bernama `MobileApi.gs`, lalu salin isi `apps-script/MobileApi.gs`.
4. Jangan menambahkan `doGet()` kedua. `Setup.gs` Anda sudah memiliki `doGet()` untuk dashboard web; `MobileApi.gs` hanya menambahkan `doPost()`.
5. Simpan project.
6. Deploy → Manage deployments → Edit deployment Web App (atau New deployment jika belum ada):
   - Execute as: **Me**
   - Who has access: **Anyone** (diperlukan agar aplikasi native dapat mengakses endpoint tanpa login Google; seluruh operasi data tetap wajib membawa token admin yang diverifikasi server).
7. Deploy dan salin URL yang berakhiran `/exec`.

**Catatan keamanan:** endpoint Apps Script menjadi dapat dijangkau publik, tetapi operasi data memanggil `requireAdmin_()` dan membutuhkan token sesi. Password tidak disimpan di aplikasi; hash dan salt berada di Script Properties. Jangan pernah membagikan URL deployment beserta password admin. Untuk penggunaan nyata, gunakan password unik yang kuat. Fungsi bootstrap hanya dapat membuat password sekali.

## B. Hubungkan aplikasi ke Apps Script

1. Salin `.env.example` menjadi `.env`.
2. Ganti URL contoh dengan URL `/exec` hasil deployment:

```env
EXPO_PUBLIC_API_URL=https://script.google.com/macros/s/ID_DEPLOYMENT_ANDA/exec
```

3. Pastikan URL tidak mengandung `/dev`; gunakan URL deployment `/exec`.

## C. Jalankan di Android untuk pengujian

Persyaratan: Node.js LTS, npm, Android phone dengan Expo Go atau Android Studio emulator.

```bash
npm install
npx expo start
```

- Untuk uji cepat: buka Expo Go di Android dan scan QR.
- Untuk APK mandiri: gunakan EAS Build (lihat bagian D).

## D. Membuat APK Android

1. Buat/masuk akun Expo.
2. Jalankan:

```bash
npx eas-cli@latest login
npx eas-cli@latest build:configure
npx eas-cli@latest build --platform android --profile preview
```

3. Jika EAS meminta konfigurasi build profile, gunakan konfigurasi `eas.json` di folder ini.
4. Setelah build selesai, unduh APK dari tautan hasil EAS Build.

## E. Menjaga sinkronisasi data

- Aplikasi membaca satu paket data melalui `getWebAppData`.
- Tambah/edit order, arsip, pembayaran, void, dan pembuatan ID invoice dijalankan melalui fungsi Apps Script yang sudah digunakan Web App.
- Spreadsheet tetap menjadi sumber data utama. Formula dan ID di sheet tidak diganti.
- Tarik layar ke bawah untuk memuat ulang data terbaru.

## Catatan fitur invoice

Versi mobile ini membuat/memastikan ID invoice pada sheet `Invoice` dan dapat membagikan rincian invoice sebagai teks melalui Android Share Sheet. Pembuatan PDF otomatis tetap menggunakan fitur cetak/PDF pada dashboard web yang sudah ada; fungsi ekspor PDF pada script lama menggunakan antarmuka Google Sheets UI dan belum diekspos sebagai endpoint mobile.

## Struktur folder

- `App.tsx` — antarmuka dan alur aplikasi Android.
- `src/api.ts` — komunikasi JSON API dan penyimpanan token.
- `src/types.ts` — tipe data spreadsheet.
- `apps-script/Auth.gs` — autentikasi admin yang diberikan, dipisahkan sebagai file Apps Script.
- `apps-script/MobileApi.gs` — endpoint JSON untuk aplikasi.
- `apps-script/Setup.gs`, `WebApi.gs`, `original-files/` — salinan sumber yang Anda unggah sebagai referensi; file original tidak perlu ditempel ulang jika sudah ada di project Apps Script.

## Pemeriksaan integrasi yang perlu dilakukan setelah deployment

1. Login pertama menampilkan form Buat Password Admin jika `OD_ADMIN_HASH` belum ada.
2. Login admin berikutnya berhasil dan sesi tetap aktif setelah aplikasi dibuka kembali.
3. Dashboard menampilkan data yang sama dengan spreadsheet.
4. Uji tambah order dengan satu atau beberapa detail item dan DP kecil.
5. Pastikan baris baru muncul di `Orderan`, `DetailOrder`, dan `Pembayaran`.
6. Uji edit, arsip, pembayaran, void, dan invoice ID pada data uji terlebih dahulu.

Jangan menguji fungsi tulis pertama kali pada order produksi penting. Gunakan satu order uji yang bisa diarsipkan.


## Pembaruan tampilan
- Navigasi bawah disederhanakan menjadi Home, Order, dan Invoice.
- Pelanggan, Pembayaran, Laporan, dan Pengaturan dipindahkan ke side drawer melalui ikon menu di header.
- Tema visual diperbarui mengikuti referensi: mint green, aksen kuning lembut, kartu putih membulat, dan navigasi bawah minimal.


## Fitur lanjutan dan UI Neo-Brutalism

Pembaruan ini menambahkan:
- Filter invoice berdasarkan nama pelanggan dan status lunas / belum lunas.
- Cetak / simpan PDF rekap piutang per pelanggan; hanya proyek yang masih memiliki sisa tagihan yang masuk, termasuk riwayat pembayaran.
- Tambah pelanggan baru langsung dari menu Pelanggan (nama dan WhatsApp).
- Pagination order (8 order per halaman).
- Pembayaran parsial / berkala: catat nominal cicilan; sisa piutang mengikuti rumus dan transaksi pembayaran pada Spreadsheet.
- Validasi server agar pembayaran mobile tidak melebihi sisa piutang order.
- Gaya Neo-Brutalism terinspirasi storefront Gumroad: outline hitam tegas, bayangan keras, sudut lebih kotak, tipografi tebal, aksen kuning.

### Dependensi cetak PDF
Setelah `npm install`, jalankan:
```bash
npx expo install expo-print
npx expo install --fix
npx expo start -c
```


### Pembaruan Google Apps Script
File `apps-script/MobileApi.gs` versi ini menambahkan aksi `createCustomer` dan validasi pembayaran parsial agar nominal cicilan tidak melampaui sisa piutang. Salin isi file ini ke file MobileApi di Apps Script, simpan, lalu Deploy > Manage deployments > Edit > New version. `Auth.gs`, `WebApi.gs`, dan `Setup.gs` yang sudah ada tidak perlu diganti.

## Pembayaran FIFO & Invoice Per Periode (fitur baru)

Versi ini menambahkan pencatatan pembayaran tingkat pelanggan:
- Admin memilih pelanggan, mengisi nominal dan tanggal pembayaran satu kali.
- Server mengurutkan desain pelanggan dari tanggal order paling lama, lalu ID order dan ID detail, kemudian mengalokasikan pembayaran otomatis (FIFO).
- Pembayaran dapat berhenti di tengah satu desain; sisa desain tersebut tetap menjadi piutang dan desain yang lebih baru belum disentuh.
- Setiap transaksi disimpan di sheet `PembayaranPelanggan`; rincian alokasi per desain disimpan di `AlokasiPembayaran`.
- Nilai alokasi juga dicatat sebagai baris pembayaran per order di sheet `Pembayaran` agar rumus rekap lama pada spreadsheet tetap sinkron.
- `Invoice Per Periode` menampilkan semua desain pada bulan yang dipilih, termasuk desain lunas. Snapshot pertama disimpan pada `InvoicePeriode` dan tidak dihitung ulang pada permintaan berikutnya.

### Update Apps Script yang wajib dilakukan

1. Buka project Apps Script yang terhubung ke spreadsheet ORDERDESAIN.
2. Ganti isi file `WebApi.gs` dengan `apps-script/WebApi.gs` dari ZIP ini.
3. Ganti isi file `MobileApi.gs` dengan `apps-script/MobileApi.gs` dari ZIP ini.
4. Biarkan `Setup.gs` dan `Auth.gs` yang sekarang tetap ada; tidak perlu menjalankan `setup()` ulang.
5. Simpan, lalu **Deploy → Manage deployments → Edit → New version → Deploy**.
6. Pastikan URL Web App yang dipakai aplikasi tetap URL deployment aktif tersebut.

Sheet `PembayaranPelanggan`, `AlokasiPembayaran`, dan `InvoicePeriode` dibuat otomatis saat fitur pertama kali dipakai. Jangan hapus atau mengosongkan ketiga sheet tersebut karena berisi riwayat transaksi, rincian alokasi, dan arsip invoice periode.

### Catatan kompatibilitas dan pengujian

- Pembayaran lama yang tersimpan di `Pembayaran` tetap dibaca sebagai pembayaran historis per order. Pembayaran baru akan menggunakan FIFO lintas order pelanggan.
- Untuk order yang memiliki `DetailOrder`, FIFO berjalan per baris desain; order tanpa detail diperlakukan sebagai satu item berdasarkan total tagihannya.
- Pemeriksaan yang dilakukan pada paket ini: parsing sintaks Apps Script dengan Node.js dan transpile sintaks TypeScript/TSX. Belum dilakukan pengujian langsung ke spreadsheet Google milik Anda atau build APK; lakukan uji transaksi nominal kecil pada salinan spreadsheet terlebih dahulu.

## Invoice multi-periode (update)
- Form Invoice Per Periode sekarang menerima bulan awal dan bulan akhir (`YYYY-MM`). Pilih bulan yang sama untuk invoice satu bulan, atau rentang seperti `2026-11` sampai `2026-12` untuk menggabungkan beberapa bulan.
- Backend menyimpan rentang sebagai kunci snapshot tersendiri, sehingga arsip November saja tidak tertukar dengan arsip November–Desember.
- Perhitungan status pembayaran periode merekonstruksi pembayaran pelanggan secara FIFO lintas order, berdasarkan tanggal pembayaran sampai akhir rentang yang dipilih. Pembayaran setelah rentang tidak mengubah invoice yang telah diarsipkan.
- Untuk rentang yang pernah dibuat sebelumnya, aplikasi tetap mengambil snapshot historis yang sama.

## Perbaikan kalender dan validasi invoice periode
- Tanggal order, deadline, dan tanggal pembayaran menggunakan kalender di dalam aplikasi (tanpa input tanggal manual).
- Rentang invoice menggunakan pemilih bulan/tahun berbentuk kalender; pengguna memilih bulan awal dan bulan akhir.
- Validasi invoice memeriksa `customerId`, `startPeriod`, dan `endPeriod` (format YYYY-MM dengan bulan 01–12) serta memastikan bulan awal tidak melewati bulan akhir.
- Perbaikan ini mengatasi bug sebelumnya yang memvalidasi properti `period` yang sudah tidak digunakan oleh form rentang bulan.
