# pdf2xlsx

Konversi PDF bertabel (nota / packing list supplier) menjadi Excel tanpa mengubah layout tabel.

- Garis tabel di PDF dipakai sebagai batas baris dan kolom Excel.
- Lebar kolom dan tinggi baris mengikuti ukuran di PDF.
- Teks (termasuk huruf Cina) masuk ke sel yang sama seperti di PDF; angka jadi angka.
- Gambar produk ditempel di sel yang sama dengan ukuran dan posisi aslinya.
- Teks di luar tabel (judul, catatan) jadi baris tambahan di atas/bawah tabel.
- Semua halaman digabung berurutan dalam satu sheet.

## Pakai

Jalankan `pdf2xlsx.exe`, klik **Pilih PDF...** (atau seret file PDF ke jendela), lalu **Konversi ke Excel**.

Mode baris perintah:

```
pdf2xlsx.exe "nota.pdf" ["hasil.xlsx"]
```

## Build

```
cargo build --release
```

`third_party/pdfium/bin/pdfium.dll` (dari [bblanchon/pdfium-binaries](https://github.com/bblanchon/pdfium-binaries), lisensi di folder yang sama) ditanam ke dalam exe lewat `include_bytes!`, jadi cukup copy `pdf2xlsx.exe` saja. Saat dijalankan dll diekstrak ke `%TEMP%\pdf2xlsx\pdfium.dll` (sekali, dipakai ulang bila ukurannya sama).

## Kalau jendela tidak muncul di PC lain

Program mencoba OpenGL dulu, lalu otomatis menjalankan ulang dirinya dengan DirectX 12 (`pdf2xlsx.exe --wgpu`). Bila keduanya gagal muncul dialog error, dan rinciannya ditulis ke `%TEMP%\pdf2xlsx\error.log`. Biasanya penyebabnya driver kartu grafis bawaan Windows (Microsoft Basic Display) atau sesi Remote Desktop; perbarui driver GPU.

Exe dibangun dengan CRT statis, jadi tidak butuh Visual C++ Redistributable.

## Batasan

- Hanya PDF berteks (bukan hasil scan). PDF scan perlu OCR dulu.
- Tabel tanpa garis: kolom ditebak dari tepi kiri teks, hasil bisa kurang rapi.
- Sel gabungan (merge) tidak dideteksi; teks ditaruh di sel kiri-atasnya.
