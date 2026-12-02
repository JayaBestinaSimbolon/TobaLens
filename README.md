# TobaLens — Dashboard Analisis Kunjungan Wisata Kawasan Danau Toba

Dashboard interaktif berbasis Streamlit untuk menganalisis pemerataan kunjungan wisatawan nusantara antar kabupaten di Kawasan Destinasi Pariwisata Super Prioritas (DPSP) Danau Toba serta pola musiman wisatawan mancanegara di Provinsi Sumatera Utara.

Proyek ini dikembangkan untuk **AI & Coding Dashboard Challenge — Festival & Expo Sains Data Nasional 2026** (Subtema: *Pariwisata dan Budaya*).

---

## Informasi Tim

- **Nama Tim:** `[Nama Tim]`
- **Perguruan Tinggi:** `[Nama Perguruan Tinggi]`
- **Ketua Tim:** `[Nama Ketua Tim]`
- **Anggota:** `[Nama Anggota 1]`, `[Nama Anggota 2]`
- **Dosen Pembimbing:** `[Nama Dosen Pembimbing]`

---

## Fitur & Halaman Aplikasi

1. **Ringkasan** — Latar belakang masalah, 3 pertanyaan analisis utama, dan 4 kartu metrik utama (total perjalanan 2025, pertumbuhan kawasan, kabupaten terbanyak, dan pertumbuhan Kabupaten Toba).
2. **Pemerataan antar kabupaten** — Filter tahun dan pilihan kabupaten, grafik batang horizontal peringkat kunjungan, grafik batang pertumbuhan 2024–2025 dengan garis rata-rata kawasan (Kabupaten Toba disorot dengan warna merah ulos), serta tabel pangsa.
3. **Pola musiman** — Grafik garis kunjungan wisatawan mancanegara (wisman) Provinsi Sumatera Utara tahun 2026 dengan slider rentang bulan dan penanganan bulan kosong (Agustus 2026) tanpa estimasi.
4. **Tren tahunan** — Pembacaan otomatis sheet `Dalam_Angka` (kerangka tahunan 2019–2025 untuk 8 kabupaten). Menampilkan pesan informatif jika data tahunan belum diisi, atau grafik tren per kabupaten jika sudah tersedia.
5. **Insight dan rekomendasi** — 4 temuan utama yang dihitung otomatis dari dataset dan 2 rekomendasi berbasis hasil analisis.
6. **Tentang data** — Penjelasan variabel, periode, sumber resmi, keterbatasan data, serta tabel daftar sumber dari dataset.

---

## Struktur Proyek

```text
TobaLens/
├── .streamlit/
│   └── config.toml           # Konfigurasi tema hijau lumut
├── data/
│   └── TobaLens_Dataset.xlsx # Dataset resmi terstruktur (5 sheet)
├── scripts/
│   └── build_dataset.py      # Skrip pembangkit file Excel dengan openpyxl
├── app.py                    # Aplikasi utama Streamlit (6 halaman)
├── requirements.txt          # Daftar dependensi Python
├── .gitignore
└── README.md
```

---

## Cara Menjalankan Secara Lokal

1. Pastikan Python 3.10+ sudah terpasang.
2. Buat dan aktifkan virtual environment, lalu pasang dependensi:
   ```bash
   python -m venv .venv
   # Windows PowerShell
   .\.venv\Scripts\Activate.ps1
   pip install -r requirements.txt
   ```
3. (Opsional) Bangun ulang dataset Excel jika diperlukan:
   ```bash
   python scripts/build_dataset.py
   ```
4. Jalankan aplikasi Streamlit:
   ```bash
   streamlit run app.py
   ```

---

## Catatan & Integritas Data

- Seluruh angka pada dashboard dibaca langsung dari `data/TobaLens_Dataset.xlsx` tanpa angka yang ditulis manual di dalam kode atau hasil perkiraan.
- Data perjalanan wisatawan nusantara (`Wisnus_Kab`) mencakup periode **Januari–Mei 2024 dan 2025** dengan satuan **jumlah perjalanan** (bukan orang unik).
- Data wisatawan mancanegara (`Wisman_Sumut`) berada pada tingkat **Provinsi Sumatera Utara** (tahun 2026) dan tidak digabungkan dengan data wisnus tingkat kabupaten.
- Sel kosong (seperti Agustus 2026 pada `Wisman_Sumut` dan tabel `Dalam_Angka`) dibiarkan kosong sesuai kondisi sumber resmi.
