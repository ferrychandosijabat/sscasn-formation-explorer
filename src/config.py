"""
Konfigurasi terpusat untuk SSCASN Interactive Formation Explorer & Custom Exporter.
Menyimpan URL endpoint API BKN 2026 terbaru, HTTP headers standar, opsi filter, dan pemetaan kolom.
"""

from __future__ import annotations

from typing import Dict, List

# Versi skema modul internal untuk mencegah cache modul basi saat hot-reload di Streamlit Cloud
MODULE_SCHEMA_VERSION: str = "2026.12"

# ============================================================================
# 1. KONFIGURASI ENDPOINT API SSCASN BKN (LIVE 2026)
# ============================================================================
DEFAULT_API_YEAR: str = "2026"
# Acuan target total alokasi kebutuhan formasi CASN/CPNS nasional 2026
NATIONAL_TARGET_FORMATIONS: int = 154_052

# Endpoint daftar event seleksi & pencarian formasi aktif pada portal https://sscasn.bkn.go.id/daftar-formasi/
DEFAULT_EVENT_URL: str = "https://api-rekrutmen.bkn.go.id/portal/api/event"
DEFAULT_SPF_URL: str = "https://api-rekrutmen.bkn.go.id/portal/api/spf"

ALL_EVENTS_ID: str = "__ALL__"
ALL_EVENTS_LABEL: str = "Semua Event Seleksi"

# Endpoint referensi pendidikan legacy (opsional bila menggunakan skema API tahun lama)
DEFAULT_REF_PENDIDIKAN_URL: str = "https://api-sscasn.bkn.go.id/2024/referensi/pendidikan"
DEFAULT_REF_INSTANSI_URL: str = "https://api-sscasn.bkn.go.id/2024/referensi/instansi"

# URL portal publik untuk tautan pendaftaran/formasi
PORTAL_BASE_URL: str = "https://sscasn.bkn.go.id/daftar-formasi/"

# ============================================================================
# 2. HTTP HEADERS & PARAMETER PAGINASI SOPAN (ANTI-BOT / CORS COMPLIANT)
# ============================================================================
DEFAULT_HEADERS: Dict[str, str] = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": "application/json, text/plain, */*",
    "Accept-Language": "id-ID,id;q=0.9,en-US;q=0.8,en;q=0.7",
    "Origin": "https://sscasn.bkn.go.id",
    "Referer": "https://sscasn.bkn.go.id/",
    "Connection": "keep-alive",
}

DEFAULT_PAGE_SIZE: int = 10
MIN_DELAY_SECONDS: float = 0.8
MAX_DELAY_SECONDS: float = 1.5
REQUEST_TIMEOUT_SECONDS: int = 25
CONNECT_TIMEOUT_SECONDS: int = 8
MAX_RETRIES: int = 3
API_CACHE_TTL_SECONDS: int = 900  # 15 menit (sesuai TTL cache portal resmi SSCASN 2026)
FORCE_REFRESH_COOLDOWN_SECONDS: int = 120  # Jeda minimal 2 menit antar paksa tarik ulang (anti-spam)
ALLOWED_API_DOMAIN_SUFFIX: str = ".bkn.go.id"

# Batas baris untuk mode tampilan kaya vs mode performa tinggi (ratusan ribu baris)
STYLER_MAX_ROWS: int = 1_500
EXCEL_RICH_STYLE_MAX_ROWS: int = 20_000

# ============================================================================
# 3. PEMETAAN FILTER PENCARIAN (JENIS PENGADAAN, FORMASI, & CONTOH PENDIDIKAN)
# ============================================================================
JENIS_PENGADAAN_OPTIONS: Dict[str, str] = {
    "Semua Pengadaan": "",
    "CPNS": "2",
    "PPPK Guru": "1",
    "PPPK Teknis": "3",
    "PPPK Tenaga Kesehatan": "4",
}

JENIS_FORMASI_OPTIONS: Dict[str, str] = {
    "Semua Jenis Formasi": "",
    "Umum": "UMUM",
    "Cumlaude (Lulusan Terbaik)": "LULUSAN TERBAIK|CUMLAUDE",
    "Penyandang Disabilitas": "DISABILITAS",
    "Putra/Putri Papua": "PAPUA",
    "Putra/Putri Kalimantan": "KALIMANTAN",
    "Diaspora": "DIASPORA",
}

TINGKAT_PENDIDIKAN_MAP: Dict[str, List[int]] = {
    "SD": [1],
    "SLTP": [5],
    "SMP": [5],
    "SLTA": [15],
    "SMA": [15],
    "SMK": [15],
    "D-I": [17, 18],
    "D-II": [19],
    "D-III": [20],
    "D-IV": [25, 30],
    "S-1": [30, 35],
    "PROFESI": [35, 36],
    "SPESIALIS": [37, 42],
    "S-2": [40],
    "S-3": [45],
}

COMMON_PENDIDIKAN_PRESETS: Dict[str, str] = {
    "S-1 FISIKA": "5100205",
    "S-1 ANTROPOLOGI SOSIAL": "5100180",
    "S-1 ANTROPOLOGI": "5100179",
    "S-1 SOSIOLOGI": "5100175",
    "S-1 ILMU KOMPUTER": "5101087",
    "S-1 MATEMATIKA": "5100202",
    "S-1 STATISTIKA": "5100208",
    "S-1 HUKUM": "5100101",
    "S-1 AKUNTANSI": "5100144",
    "S-1 MANAJEMEN": "5100170",
    "S-1 PSIKOLOGI": "5100917",
    "S-1 SEMUA JURUSAN": "SEMUA",
    "SLTA/SMA SEDERAJAT": "3000006",
}

# ============================================================================
# 4. PEMETAAN KOLOM JSON API (2026 & LEGACY) -> DATAFRAME INTERAKTIF
# ============================================================================
COLUMN_MAPPING: Dict[str, str] = {
    "formasi_id": "ID Formasi",
    "nama_event": "Nama Seleksi",
    "ins_nm": "Instansi",
    "jp_nama": "Jenis Pengadaan",
    "formasi_nm": "Jenis Formasi",
    "jabatan_nm": "Jabatan",
    "lokasi_nm": "Unit Penempatan",
    "pendidikan_nm": "Kualifikasi Pendidikan",
    "jumlah_formasi": "Kuota Formasi",
    "gaji_min": "Gaji Minimum (Rp)",
    "gaji_max": "Gaji Maksimum (Rp)",
    "rentang_usia": "Rentang Usia",
    "jumlah_ms": "Pelamar MS",
    "disable": "Ramah Disabilitas",
    "jobdesc": "Deskripsi Pekerjaan",
    "persyaratan": "Persyaratan Administrasi",
}

DISPLAY_COLUMNS: List[str] = [
    "Instansi",
    "Jabatan",
    "Unit Penempatan",
    "Kualifikasi Pendidikan",
    "Nama Seleksi",
    "Jenis Pengadaan",
    "Jenis Formasi",
    "Kuota Formasi",
    "Gaji Minimum (Rp)",
    "Gaji Maksimum (Rp)",
    "Rentang Usia",
    "Ramah Disabilitas",
    "Deskripsi Pekerjaan",
    "Persyaratan Administrasi",
    "ID Formasi",
]
