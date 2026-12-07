# Katalog Kitab Syaikh Muhammad bin Shalih Al-Utsaimin

Halaman katalog web statis untuk mencari **gambar sampul**, **harga (IDR)**, dan **estimasi total belanja** (+ **PPN 11%**) dari 197 karya ilmiah Syaikh Muhammad bin Shalih Al-Utsaimin *rahimahullah* (Muassasah Al-Utsaimin).

## Fitur
- Pencarian instan judul Arab (mengabaikan harakat serta menyamakan `أ/إ/آ` dan `ة/ه`) maupun kategori bahasa Indonesia.
- Filter per kategori & pengurutan harga.
- **Keranjang Estimasi Harga** (disimpan otomatis di `localStorage` browser):
  - Tambah / kurangi jumlah kitab (`+` / `-`).
  - Perhitungan otomatis **Subtotal**, **PPN 11%**, dan **Total Akhir**.
  - Tombol **Salin Ringkasan** untuk langsung ditempel ke WhatsApp atau catatan.

## Cara Deploy ke GitHub Pages
1. Inisialisasi git di folder ini lalu *push* ke repositori GitHub Anda:
   ```bash
   git init
   git add .
   git commit -m "Initial catalog with cart and 11% PPN"
   git branch -M main
   git remote add origin https://github.com/<username>/<nama-repo>.git
   git push -u origin main
   ```
2. Buka repositori di GitHub → **Settings → Pages**.
3. Pada **Source**, pilih **Deploy from a branch** → Branch **`main`** dan folder **`/ (root)`** → klik **Save**.
4. Tunggu beberapa saat, halaman akan aktif di `https://<username>.github.io/<nama-repo>/`.
