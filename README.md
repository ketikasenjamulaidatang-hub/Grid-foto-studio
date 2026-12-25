# GridFoto Studio

Aplikasi web (PWA) dan desktop Windows (`.exe` / Python Tkinter v3.4) untuk memasukkan foto dokumentasi FTTH (Tiang, ODC, ODP, dan Port) ke template Excel (`.xlsx`) berumus secara otomatis tanpa menghapus atau mengubah rumus Excel.

## Fitur Utama

- **Perlindungan Rumus Excel**: Hanya membaca nilai hasil rumus untuk pencocokan lalu menyisipkan gambar ke kolom target sehingga seluruh rumus (`=VLOOKUP`, `=IF`, `=ROUND`, dan lainnya) tetap utuh.
- **Deteksi Sheet OPM Otomatis**: Memproses sheet `OPM ODC(...)` dan `OPM ODP(...)` serta otomatis melewati sheet `Testcomm` / `testcom`.
- **Pembacaan ID Header & Kolom Foto 1550**: Membaca ID ODC/ODP dari baris label di atas tiap blok kolom (termasuk header bertingkat 2 baris `Foto` + `1550`) dan mengabaikan kolom angka `OPM Test 1550`.
- **Pencocokan Port & Input**: Mendukung keterangan nama foto di bagian belakang seperti `INPUT`, `PORT 1–4` (ODC), dan `PORT 1–8` (ODP), dengan perlindungan batas agar ID/induk tidak tertukar dengan sufiks child atau nomor port.
- **Ukuran Foto Presisi (TwoCellAnchor)**: Koordinat sudut foto dikunci langsung ke batas sel/kolom Excel dalam satuan EMU asli sesuai standar OOXML, akurat di Microsoft Excel, WPS Office, dan LibreOffice.
- **Mode Penyesuaian Gambar**: Mendukung **Pas Sel** (bawaan, memenuhi seluruh kotak tanpa memotong angka OPM), **Fit Utuh** (proporsional dan ikut memperbesar foto kecil), dan **Fill / Crop**.
- **Pemrosesan Lokal**: File Excel dan folder foto diproses langsung di perangkat pengguna tanpa diunggah ke server.

## Versi Rilis

### 1. Web & Android / iOS (PWA)
- Berjalan langsung di browser modern dan mendukung mode offline.
- Pada Chrome/Edge (Android atau desktop), gunakan tombol **Pasang App** di bagian atas aplikasi untuk memasangnya ke layar utama.
- Pada iOS Safari, gunakan menu **Bagikan (Share)** → **Tambahkan ke Layar Utama**.
- Untuk kebutuhan file `.apk`, publikasikan aplikasi web ini lalu masukkan URL publiknya ke [PWABuilder](https://www.pwabuilder.com).

### 2. Desktop Windows (`.exe` / Python v3.4)
- File sumber tersedia di `python/foto_tiang_v3_4.py` (dengan dukungan tambahan konversi foto HEIC/HEIF melalui `pillow-heif` dan ekspor audit CSV).
- Repository ini dilengkapi workflow **GitHub Actions** (`.github/workflows/build-exe.yml`) yang otomatis membangun `FotoTiangStudio.exe` di server Windows.
- Cara mengunduh `.exe` dari GitHub:
  1. Buka tab **Actions** di repository GitHub.
  2. Pilih workflow **Build Windows EXE** (otomatis berjalan saat push perubahan pada folder `python/` atau jalankan manual lewat tombol **Run workflow**).
  3. Setelah selesai, gulir ke bagian **Artifacts** dan unduh **`FotoTiangStudio-Windows-EXE`**.
- Untuk build manual di Windows lokal:
  ```bash
  pip install -r python/requirements.txt pyinstaller
  python -m PyInstaller --noconfirm --clean --onefile --windowed --name "FotoTiangStudio" --collect-all pillow_heif python/foto_tiang_v3_4.py
  ```

## Pengembangan Web Lokal

```bash
npm install
npm run dev
npm run build
```

## Struktur Direktori Penting

- `src/` — Aplikasi web React + Vite + TypeScript (mesin pencocokan, ekspor ExcelJS, generator skrip Python, dan komponen PWA).
- `public/` — Aset ikon PWA (`pwa-192x192.png`, `pwa-512x512.png`, `pwa-maskable-512x512.png`, `apple-touch-icon.png`, `icon.svg`).
- `python/foto_tiang_v3_4.py` — Skrip desktop Python Tkinter v3.4.
- `python/requirements.txt` — Daftar dependensi Python.
- `.github/workflows/build-exe.yml` — Workflow GitHub Actions untuk membangun `FotoTiangStudio.exe`.
