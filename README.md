# APV MC Online — Aplikasi Transaksi Jual-Beli & Print Epson LX-310 (10cm × 14cm)

Aplikasi berbasis **Google Apps Script + Google Sheets** yang dibangun dengan acuan workbook `APV MC online.xlsm` (**PT ALMARA PUTRA VALASINDO**), dioptimalkan untuk pencatatan transaksi valas dan pencetakan nota **Epson LX-310 ukuran kertas 10cm × 14cm** (baik mode **Struk Lengkap** maupun **Form NCR Pre-Printed**), serta mendukung **Batch Print banyak nomor invoice sekaligus dalam sekali klik**.

---

## Struktur File

- `src/appsscript.json` — Konfigurasi runtime V8 & Web App Google Apps Script (`Asia/Jakarta`).
- `src/Code.gs` — Backend Google Apps Script:
  - Membaca & menulis transaksi pada sheet **`jual-beli`** (otomatis fallback ke `jual_beli` jika menggunakan sheet hasil impor Excel).
  - Mengelola database customer pada sheet **`data_custumer`**, master valas & profil pada **`menu`**, mutasi transfer pada **`rekening`**, serta konfigurasi pada **`pengaturan_app`**.
  - Otomatisasi `setupSheets()` untuk membuat header kolom lengkap (dengan kolom `ID`, `Metode Bayar`, `Kasir`, `Counter`, `Status Threshold`, `Status`, dll.) sekaligus tetap kompatibel membaca kolom lama dari `APV MC online.xlsm`.
- `src/Index.html` — Antarmuka aplikasi web (4 Tab: Transaksi Jual-Beli, Riwayat & Print Massal, Data Customer, Pengaturan & Printer LX-310).
- `src/Styles.html` — Styling UI modern + CSS `@media print` khusus **`@page { size: 100mm 140mm; margin: 0; }`** (atau `140mm 100mm` untuk mode landscape).
- `src/Scripts.html` — Logika client-side: keranjang multi-valas, cek akumulasi threshold bulanan customer, filter & seleksi multi-invoice, cetak massal 1 klik, serta WhatsApp struk.
- `preview/server.js` — Server preview lokal Node.js (tanpa dependensi eksternal) untuk mengetes aplikasi & preview cetak langsung di browser sebelum deploy ke Google Apps Script.

---

## Struktur Kolom Sheet `"jual-beli"`

| Kolom | Nama Header | Keterangan |
|---|---|---|
| A | `ID` | ID unik baris (`TRX-yymmddHHmmss-xx`) |
| B | `No` | Nomor urut baris |
| C | `Tanggal` | Tanggal transaksi (`yyyy-MM-dd`) |
| D | `Invoice` | Nomor invoice (format `NNNNyymmddHHmm`) |
| E | `ID CIF` | Kode nasabah (`AMR-...` / `P-...`) |
| F | `Jenis` | `Beli` atau `Jual` |
| G | `No Tlp` | Nomor telepon customer |
| H | `Nama Customer` | Nama lengkap customer |
| I | `Item Ke` | Urutan valas dalam 1 invoice (`1, 2, ...`) |
| J | `Valas` | Kode mata uang (31+ valas dari sheet `menu`) |
| K | `Rate` | Kurs Rupiah |
| L | `Qty` | Jumlah valas |
| M | `Total` | Subtotal Rupiah (`Rate × Qty`) |
| N | `Metode Bayar` | `Cash` / `Transfer Full` / `Transfer Sebagian + Cash` |
| O | `Transfer` | Nominal transfer (Rp) |
| P | `Cash` | Nominal tunai (Rp) |
| Q–S | `ID CIF / No Tlp / Nama Penerima` | Data kuasa / penerima valas |
| T–U | `Kasir` / `Counter` | Nama petugas kasir dan counter |
| V | `Status Threshold` | `Aman` / `Melebihi Threshold` |
| W–Y | `Warga Negara`, `Alamat`, `Jenis Nasabah` | Detail kelengkapan nota |
| Z–AB | `Tgl Update`, `User Update`, `Status` | Audit trail & status (`Aktif` / `Batal`) |

---

## Cara Deploy ke Google Sheets + Apps Script

### Opsi A — Manual lewat Browser (Paling Mudah)
1. Buka Google Sheets Anda (bisa spreadsheet baru atau hasil impor `APV MC online.xlsm`).
2. Pastikan nama sheet transaksi adalah **`jual-beli`** (atau biarkan `jual_beli`, aplikasi otomatis mengenalinya).
3. Klik **Extensions → Apps Script**.
4. Salin seluruh isi file di folder `src/`:
   - `Code.gs`
   - `Index.html` (File → New → HTML file, beri nama `Index`)
   - `Styles.html` (beri nama `Styles`)
   - `Scripts.html` (beri nama `Scripts`)
   - `appsscript.json` (aktifkan *Show "appsscript.json" manifest file in editor* di Project Settings)
5. Simpan (`Ctrl+S`), lalu jalankan fungsi `setupSheets` sekali dari editor untuk memverifikasi/membuat struktur sheet.
6. Klik **Deploy → New deployment → Web app**, pilih **Execute as: Me**, **Who has access: Anyone** (atau *Only myself* / sesuai kebutuhan kantor), lalu buka URL Web App-nya.

### Opsi B — Menggunakan `clasp` CLI
```bash
npm install -g @google/clasp
clasp login
cp .clasp.json.example .clasp.json
# Isi scriptId di .clasp.json
clasp push
```

---

## Cara Setting Printer Epson LX-310 (Kertas 10cm × 14cm)

1. Buka **Control Panel → Devices and Printers → Klik kanan EPSON LX-310 → Printing Preferences**.
2. Pada tab **Layout / Paper**, klik **User Defined Paper** dan buat ukuran baru:
   - **Paper Width**: `10.00 cm` (`100 mm`)
   - **Paper Height**: `14.00 cm` (`140 mm`)
3. Saat menekan tombol **Cetak Sekarang (LX-310)** di aplikasi:
   - Pilih **Destination**: `EPSON LX-310`
   - **Paper Size**: pilih ukuran custom `10cm x 14cm`
   - **Margins**: `None`
   - **Scale**: `Default / 100%`
   - Matikan centang **Headers and footers**.
4. Gunakan **Mode Struk Lengkap** untuk kertas polos `10×14cm`, atau **Mode Form NCR Pre-Printed** (dengan pengaturan **Offset X/Y mm**) jika mencetak di atas blangko nota NCR yang sudah tercetak kolomnya.

---

## Menjalankan Preview Lokal (Tanpa Google Account)

```bash
node preview/server.js
# Buka http://127.0.0.1:3456 di browser
```
