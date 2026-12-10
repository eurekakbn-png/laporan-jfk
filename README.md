# Olah Data Top 20 Produk Terlaris (Moka POS)

Aplikasi Streamlit untuk mengolah file Moka POS **Report Item Details** dan menghasilkan:

- `Top20_Dengan_ATK_<tanggal data>.xlsx`
- `Top20_Tanpa_ATK_<tanggal data>.xlsx`
- `Riwayat_Moka_Kumulatif_<tanggal data>.csv` untuk dipakai pada hari berikutnya.

Setiap Excel berisi sheet `Top 20 Qty`, `Top 20 Rupiah`, `Data`, `Total per Brand`, `Total per Kategori`, `Laporan WA`, dan `Pemeriksaan`.

## Cara menjalankan

```bash
pip install -r requirements.txt
streamlit run app_laporan_jfk_streamlit.py
```

## Laporan kumulatif harian

Pada hari pertama, unggah file Moka. Pada hari berikutnya, unggah file `Riwayat_Moka_Kumulatif.csv` hasil unduhan sebelumnya dan file Moka terbaru. Aplikasi menghapus baris yang tumpang tindih antarfile, tetapi mempertahankan semua baris sumber di CSV riwayat agar refund di hari berikutnya tetap dapat dicocokkan dengan transaksi asal. Jika ekspor Moka sudah mencakup sejak hari pertama, cukup unggah ekspor kumulatif tersebut.

## Aturan utama

- Refund penuh dipasangkan menggunakan nomor struk dari teks `Full Refund for:` dan SKU. Penjualan asal serta baris refund dihapus bersama jika nilai dan kuantitas cocok.
- Refund parsial/tanpa pasangan dan Event Type selain Payment/Refund/Cancel/Void dicantumkan di sheet `Pemeriksaan`.
- `Custom Amount` tidak diranking, tetapi tetap masuk ke jumlah baris dan nilai laporan.
- Brand Suma Alpha Indonesia, kategori Stationary, dan nama berawalan `ATK-`, `AM-`, `BTK-`, atau `BTB-` diperlakukan sebagai ATK.
- Kategori `1702 MERCHANDISE` diperlakukan sebagai Merchandise dan nama brand laporan diubah menjadi `THYNKLAB`.
- Kartu belajar dan APE dalam kategori buku tetap dihitung sebagai Buku.
- Nama produk dengan SKU `311-` dipakai apa adanya; SKU lainnya mendapat awalan `TB | `.
