# PERANCANGAN DASHBOARD BUSINESS INTELLIGENCE MULTI-UNIT UNTUK PEMANTAUAN KINERJA PROPERTI AKOMODASI

## 1. Deskripsi Proyek

Proyek ini merupakan penelitian mengenai perancangan dan pengembangan Dashboard Business Intelligence Multi-Unit untuk pemantauan kinerja properti akomodasi pada PT Madhava Kreasi Indonesia, khususnya divisi Clamonic.

Sistem dikembangkan untuk mengintegrasikan data reservasi dari beberapa unit properti yang sebelumnya tersedia dalam format Microsoft Excel menjadi informasi yang terstruktur dan interaktif.

Dashboard dirancang untuk membantu proses pemantauan dan perbandingan kinerja properti berdasarkan jumlah reservasi, jumlah kamar terjual, pendapatan, sumber pemesanan melalui Online Travel Agent (OTA), serta indikator lainnya sesuai ketersediaan data.

## 2. Tujuan Penelitian

1. Mengintegrasikan data reservasi dari beberapa unit properti akomodasi.
2. Melakukan pengolahan dan transformasi data melalui proses ETL.
3. Merancang penyimpanan data terstruktur menggunakan konsep Data Warehouse.
4. Mengembangkan dashboard interaktif untuk pemantauan kinerja properti.
5. Mendukung proses analisis dan pengambilan keputusan berbasis data.

## 3. Teknologi yang Digunakan

- Python
- Streamlit
- Pandas
- Plotly
- SQLite
- Microsoft Excel

## 4. Struktur Repository

```text
Seminar-Proposal/
├── Raw/
│   └── Data mentah reservasi
├── Process/
│   └── Hasil preprocessing dan integrasi data
├── Notebook/
│   └── Source code dan pengembangan sistem
├── Reference/
│   └── Jurnal dan referensi penelitian
└── README.md
```

## 5. Alur Pengembangan Sistem

1. Pengumpulan data reservasi dalam format Excel.
2. Pemeriksaan struktur dan kualitas data.
3. Preprocessing dan data cleaning.
4. Integrasi data antarproperti.
5. Penerapan proses ETL.
6. Penyimpanan data ke dalam database.
7. Pengembangan dashboard menggunakan Streamlit.
8. Pengujian dan evaluasi sistem.

## 6. Cara Menjalankan Dashboard

Persyaratan:
- Python telah terinstal.
- Library yang dibutuhkan telah tersedia.
- Source code dan data pendukung telah disiapkan.

Perintah menjalankan aplikasi:

```bash
py -3.11 -m pip install -r requirements.txt
py -3.11 -m streamlit run app.py
```

Kemudian buka alamat berikut pada browser:

http://localhost:8501

Catatan: Lokasi file aplikasi dan requirements.txt perlu disesuaikan dengan struktur folder project yang digunakan.

## 7. Dokumentasi dan Referensi

- Repository GitHub: [Masukkan URL repository]
- Dokumen Proposal Skripsi: [Masukkan URL dokumen]
- Dokumentasi Dashboard: [Masukkan URL jika tersedia]
- Referensi Penelitian: Tersimpan pada folder Reference.

## 8. Status Pengembangan

Proyek ini dikembangkan secara bertahap sesuai dengan proses penelitian.

- [x] Persiapan repository GitHub.
- [ ] Pengumpulan dan pemeriksaan data.
- [ ] Preprocessing dan data cleaning.
- [ ] Integrasi data.
- [ ] Perancangan Data Warehouse.
- [ ] Pengembangan dashboard.
- [ ] Pengujian sistem.
- [ ] Dokumentasi hasil penelitian.

## 9. Informasi

Penelitian: Perancangan Dashboard Business Intelligence Multi-Unit untuk Pemantauan Kinerja Properti Akomodasi.

Objek Penelitian: PT Madhava Kreasi Indonesia – Divisi Clamonic.

Repository ini digunakan sebagai dokumentasi proses penelitian dan pengembangan sistem.
