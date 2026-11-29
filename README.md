# 🇮🇩 SSCASN Interactive Formation Explorer & Custom Exporter

Aplikasi web lokal berbasis **Streamlit** untuk mencari, menyaring ulang secara instan (*client-side filtering*), memilih daftar pendek (*shortlist*) menggunakan kotak centang (*multi-row checkbox*), serta mengekspor data formasi **CASN / CPNS / PPPK** dari portal **SSCASN BKN** ke format **CSV**, **Excel (.xlsx)**, dan **JSON**.

---

## ✨ Fitur Utama

1. **Panel Pencarian Dinamis (Sidebar):**
   - Mendukung pencarian bebas berdasarkan **Kualifikasi Pendidikan** (misal: `S-1 FISIKA`, `S-1 ANTROPOLOGI SOSIAL`, `S-1 AKUNTANSI`, atau langsung kode referensi numerik BKN) lengkap dengan tombol **🔎 Cek Kode** untuk mengambil daftar referensi resmi dari API BKN.
   - Filter tambahan opsional: **Jenis Pengadaan** (`CPNS`, `PPPK Guru`, `PPPK Teknis`, `PPPK Tenaga Kesehatan`), **Jenis Formasi** (`Umum`, `Cumlaude`, `Disabilitas`, `Putra/Putri Papua`, dll.), **Nama Instansi**, dan **Nama Jabatan**.
2. **Polite API Pagination Engine (`src/fetcher.py`):**
   - Menarik seluruh halaman hasil pencarian secara otomatis dengan indikator progres halaman *real-time* (`st.status` & `st.progress`).
   - Dilengkapi HTTP header peramban standar (`User-Agent`, `Origin`, `Referer`) dan jeda acak sopan (`0.8 – 1.5 detik` antar halaman) untuk mencegah pemblokiran *rate-limit*.
   - Menyediakan **Mode Simulasi (Demo Offline)** pada *Pengaturan Lanjutan* agar antarmuka dan fitur ekspor tetap dapat diuji kapan saja saat portal SSCASN BKN sedang di luar jadwal pendaftaran.
3. **State Persistence & Instant Client-Side Explorer:**
   - Hasil tarikan disimpan di `st.session_state["df_formations"]`, sehingga pencarian kata kunci lokal (lokasi, unit kerja, jabatan), filter gaji minimum, pengurutan, dan pencentangan baris berjalan instan tanpa memanggil ulang API BKN.
4. **Tabel Checkbox Multi-Baris & Dual-Mode Exporter (`src/exporter.py`):**
   - **Unduh Semua Hasil Filter:** Ekspor seluruh baris hasil penyaringan ke `.csv` (UTF-8 BOM), `.xlsx` (terformat rapi dengan *freeze header* & pemisah ribuan), atau `.json`.
   - **Unduh Formasi Terpilih (*Shortlist*):** Ekspor khusus baris-baris formasi yang dicentang oleh pengguna pada tabel interaktif.

---

## 📂 Struktur Direktori

```text
.
├── src/
│   ├── __init__.py
│   ├── config.py          # Konfigurasi URL API SSCASN, HTTP headers, preset, & pemetaan kolom
│   ├── fetcher.py         # Resolusi kode pendidikan, paginasi API sopan, & mode simulasi
│   ├── exporter.py        # Konverter DataFrame ke bytes CSV, Excel (.xlsx), dan JSON
│   └── app.py             # Antarmuka utama Streamlit (Sidebar, KPI, Tabel Checkbox, Dual Download)
├── requirements.txt       # Daftar pustaka Python (streamlit, pandas, requests, openpyxl)
└── README.md              # Dokumentasi instalasi & penggunaan
```

---

## 🚀 Panduan Instalasi & Menjalankan Aplikasi

### Prasyarat
- **Python 3.11+** (teruji juga pada Python 3.12)

### 1. Buat Virtual Environment (Opsional namun Disarankan)
```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
```

### 2. Instal Dependensi
```powershell
pip install -r requirements.txt
```

### 3. Jalankan Aplikasi (Tanpa Terminal — Klik 2x di Windows)
Cukup **klik 2x** berkas aplikasi **`SSCASN Explorer`** (`SSCASN Explorer.lnk` atau `SSCASN Explorer.bat`) di dalam folder proyek:
- Server Streamlit otomatis menyala di latar belakang tanpa jendela terminal hitam (*CMD*).
- Halaman `http://localhost:8501` otomatis terbuka di peramban utama Anda.
- Tersedia jendela kontrol kecil dengan tombol **Pasang Shortcut Desktop** (untuk menaruh ikon aplikasi di layar Desktop Windows Anda) dan **Matikan Server & Keluar**.

*(Alternatif melalui terminal: `streamlit run src/app.py`)*

---

## 🔎 Cara Mengecek & Memperbarui Endpoint API SSCASN BKN

Aplikasi ini telah dikonfigurasi menggunakan **Endpoint Live BKN 2026** terbaru yang digunakan langsung oleh halaman resmi `https://sscasn.bkn.go.id/daftar-formasi/`:
- **Endpoint Aktif (2026):** `https://api-rekrutmen.bkn.go.id/portal/api/spf`

Apabila pada periode seleksi berikutnya BKN memperbarui alamat *endpoint* API:

1. Buka situs resmi `https://sscasn.bkn.go.id/daftar-formasi/` melalui Google Chrome / Microsoft Edge.
2. Tekan `F12` untuk membuka **Developer Tools** $\rightarrow$ pilih tab **Network** $\rightarrow$ pilih filter **Fetch/XHR**.
3. Muat ulang halaman (`Ctrl+R`), lalu amati *request* JSON yang mengarah ke domain BKN (misal `https://api-rekrutmen.bkn.go.id/portal/api/spf`).
4. Anda dapat langsung mengganti URL tersebut melalui menu akordion **⚙️ Pengaturan lanjutan & API** di sidebar aplikasi, atau memperbarui konstanta `DEFAULT_SPF_URL` di dalam `src/config.py`.
