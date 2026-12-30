# Rekap Penjualan

Mengubah file penjualan toko (Excel atau CSV) menjadi presentasi PowerPoint enam slide bergaya konsultan. Semuanya dihitung di browser, jadi datanya tidak dikirim ke mana pun.

**Situs:** https://ghozi-abdullah.github.io/Portfolio-Ghozi-Abdullah/rekap-penjualan/ (ada juga [versi bahasa Inggris](https://ghozi-abdullah.github.io/Portfolio-Ghozi-Abdullah/rekap-penjualan/?lang=en))

![Enam slide hasil Rekap Penjualan](assets/img/slide.jpg)

Toko Contoh dan semua angkanya karangan.

## Isi presentasinya

| Slide | Isinya |
| --- | --- |
| Sampul | Nama toko, bulan, dan garis omzet tiap cabang |
| Ringkasan | Omzet, transaksi, rata-rata belanja, capaian target, dan empat kesimpulan utama |
| Tren | Omzet tiga belas bulan, target tiap bulan, dan pertumbuhan dari tahun lalu |
| Kategori | Porsi tiap kategori dan berapa rupiah yang ditambah atau dikurangi dari bulan lalu |
| Cabang | Peringkat, capaian target, dan selisihnya dalam rupiah |
| Tindak lanjut | Temuan yang dampaknya paling besar dan langkah yang disarankan |

Judul tiap slide berupa kesimpulan dan ditulis otomatis dari angkanya. Grafik dan tabelnya asli PowerPoint, jadi masih bisa diedit. Slide yang datanya tidak ada akan dilewati.

## Kolom yang dibaca

Yang wajib hanya **Tanggal** dan **Total** (atau Harga dan Jumlah). Cabang, Kategori, Produk, No Transaksi, dan lembar Target boleh tidak ada. Judul kolomnya boleh berbeda, misalnya Tgl, Omzet, Outlet, atau Order Date. Kalau tebakannya salah, kolomnya bisa dicocokkan sendiri di halaman.

Contoh isian ada di [`contoh/`](contoh): data tiga belas bulan dan templat kosong, dalam bahasa Indonesia dan Inggris.

## Cara menghitung

- **Omzet** adalah jumlah kolom Total pada bulan laporan.
- **Transaksi** dihitung dari nomor transaksi yang berbeda, sekali per cabang per hari. **Rata-rata belanja** adalah omzet dibagi transaksi.
- **Capaian target** dibulatkan ke bawah, jadi 99,8% ditulis 99%.
- **Bulan yang belum penuh** dibandingkan dengan tanggal yang sama di bulan sebelumnya.
- **Temuan** dipilih dari perubahan yang rupiahnya paling besar, dengan aturan tetap di [`js/hitung.js`](js/hitung.js). Data yang sama selalu menghasilkan tulisan yang sama.

## Isi folder

| Berkas | Tugasnya |
| --- | --- |
| `js/baca.js` | Membaca .xlsx dan .csv, termasuk tanggal dan angka yang tersimpan sebagai teks |
| `js/kolom.js` | Mengenali kolom dan menyusun datanya |
| `js/hitung.js` | Semua angka laporan dan pemilihan temuan |
| `js/dek.js` | Isi dan posisi benda di tiap slide |
| `js/pratinjau.js`, `js/pptx.js` | Menggambar daftar yang sama ke layar dan ke PowerPoint |
| `js/bahasa.js`, `js/teks.js` | Tulisan di slide dan di halaman, dalam dua bahasa |
| `js/pekerja.js` | Menjalankan pembacaan dan hitungan di latar belakang |
| `js/contoh.js` | Pembuat data contoh |

Tidak ada langkah build. Untuk mencobanya di komputer sendiri:

```bash
python3 -m http.server 8000     # lalu buka http://localhost:8000
node alat/uji.mjs               # uji angka, tanggal, dan isi slide
python3 alat/contoh_excel.py    # membuat ulang isi folder contoh/
```

## Batasannya

- Format .xls lama dan file yang dikunci kata sandi tidak bisa dibaca. Simpan dulu sebagai .xlsx.
- Mata uangnya rupiah.
- Temuan dan langkah hanya melihat angka, jadi cocokkan dulu dengan kondisi di toko.

## Lisensi pihak lain

[PptxGenJS](https://github.com/gitbrent/PptxGenJS) dan [fflate](https://github.com/101arrowz/fflate) memakai lisensi MIT. Huruf di `assets/fonts` adalah potongan dari Archivo, Gelasio, dan Liberation Sans dengan lisensi SIL Open Font License 1.1. Teks lengkapnya ada di [`LISENSI-PIHAK-LAIN.txt`](LISENSI-PIHAK-LAIN.txt).
