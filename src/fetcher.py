"""
Modul penarikan data API SSCASN BKN (mendukung penuh skema API 2026 terbaru
`https://api-rekrutmen.bkn.go.id/portal/api/spf` sekaligus skema paginasi legacy
`/portal/spf?offset=...`), lengkap dengan header anti-bot, pencocokan jenjang
"SEMUA JURUSAN", penanganan error ramah pengguna, dan mode simulasi offline.
"""

from __future__ import annotations

import gc
import html
import importlib
import importlib.util
import random
import re
import sys
import threading
import time
from pathlib import Path
from typing import Any, Callable, Dict, Generator, List, Optional, Tuple
from urllib.parse import urlparse

import pandas as pd
import requests

_FETCHER_DIR = Path(__file__).resolve().parent
if str(_FETCHER_DIR) not in sys.path:
    sys.path.insert(0, str(_FETCHER_DIR))


def _load_config_module() -> Any:
    """Memuat modul `config` dengan proteksi KeyError saat Streamlit Cloud hot-reload."""
    last_err: BaseException | None = None
    for attempt in range(3):
        try:
            return importlib.import_module("config")
        except (KeyError, ImportError) as exc:
            last_err = exc
            time.sleep(0.05 * (attempt + 1))

    cfg_path = _FETCHER_DIR / "config.py"
    spec = importlib.util.spec_from_file_location("config", cfg_path)
    if spec is None or spec.loader is None:
        raise ImportError(f"Gagal memuat config.py dari {cfg_path}") from last_err
    mod = importlib.util.module_from_spec(spec)
    sys.modules["config"] = mod
    spec.loader.exec_module(mod)
    return mod


_cfg = _load_config_module()

ALLOWED_API_DOMAIN_SUFFIX = _cfg.ALLOWED_API_DOMAIN_SUFFIX
API_CACHE_TTL_SECONDS = _cfg.API_CACHE_TTL_SECONDS
COLUMN_MAPPING = _cfg.COLUMN_MAPPING
COMMON_PENDIDIKAN_PRESETS = _cfg.COMMON_PENDIDIKAN_PRESETS
CONNECT_TIMEOUT_SECONDS = _cfg.CONNECT_TIMEOUT_SECONDS
DEFAULT_HEADERS = _cfg.DEFAULT_HEADERS
DEFAULT_PAGE_SIZE = _cfg.DEFAULT_PAGE_SIZE
DEFAULT_REF_PENDIDIKAN_URL = _cfg.DEFAULT_REF_PENDIDIKAN_URL
DEFAULT_SPF_URL = _cfg.DEFAULT_SPF_URL
DISPLAY_COLUMNS = _cfg.DISPLAY_COLUMNS
FORCE_REFRESH_COOLDOWN_SECONDS = _cfg.FORCE_REFRESH_COOLDOWN_SECONDS
JENIS_FORMASI_OPTIONS = _cfg.JENIS_FORMASI_OPTIONS
JENIS_PENGADAAN_OPTIONS = _cfg.JENIS_PENGADAAN_OPTIONS
MAX_DELAY_SECONDS = _cfg.MAX_DELAY_SECONDS
MAX_RETRIES = _cfg.MAX_RETRIES
MIN_DELAY_SECONDS = _cfg.MIN_DELAY_SECONDS
PORTAL_BASE_URL = _cfg.PORTAL_BASE_URL
REQUEST_TIMEOUT_SECONDS = _cfg.REQUEST_TIMEOUT_SECONDS
TINGKAT_PENDIDIKAN_MAP = _cfg.TINGKAT_PENDIDIKAN_MAP


class SSCASNFetchError(Exception):
    """Exception khusus ketika penarikan data dari API SSCASN gagal."""


class PaginationProgress:
    """Representasi status progres penarikan / paginasi data (aman terhadap reload konkurensi Python 3.14)."""

    __slots__ = (
        "current_page",
        "total_pages",
        "fetched_records",
        "total_records",
        "offset",
        "message",
    )

    def __init__(
        self,
        current_page: int,
        total_pages: Optional[int],
        fetched_records: int,
        total_records: Optional[int],
        offset: int,
        message: str,
    ) -> None:
        self.current_page = current_page
        self.total_pages = total_pages
        self.fetched_records = fetched_records
        self.total_records = total_records
        self.offset = offset
        self.message = message


ProgressCallback = Callable[[PaginationProgress], None]

# Cache hemat memori untuk endpoint bulk 2026: menyimpan (timestamp, DataFrame ternormalisasi, daftar unik jurusan)
_BULK_DF_CACHE: Dict[str, Tuple[float, pd.DataFrame, List[str]]] = {}
_BULK_TEXT_OPTIONS_CACHE: Dict[str, Tuple[float, List[str], List[str]]] = {}
_CACHE_LOCK = threading.Lock()
_LAST_FORCE_REFRESH_TS: float = 0.0


def validate_bkn_api_url(url: str) -> str:
    """
    Memvalidasi bahwa URL endpoint hanya mengarah ke domain resmi BKN (`*.bkn.go.id`)
    melalui protokol HTTPS untuk mencegah penyalahgunaan SSRF saat aplikasi dibuka ke publik.
    """
    cleaned = url.strip()
    if not cleaned:
        raise SSCASNFetchError("URL endpoint API tidak boleh kosong.")

    parsed = urlparse(cleaned)
    hostname = (parsed.hostname or "").lower()
    if parsed.scheme.lower() != "https" or parsed.username or parsed.password:
        raise SSCASNFetchError(
            "URL endpoint tidak diizinkan demi keamanan: wajib menggunakan HTTPS ke domain resmi BKN (*.bkn.go.id)."
        )
    if not (hostname == "bkn.go.id" or hostname.endswith(ALLOWED_API_DOMAIN_SUFFIX)):
        raise SSCASNFetchError(
            f"Domain '{hostname or '-'}' tidak diizinkan. Demi keamanan publik, hanya domain resmi "
            "*.bkn.go.id yang dapat diakses."
        )
    return cleaned


def _build_session(custom_headers: Optional[Dict[str, str]] = None) -> requests.Session:
    """Membuat instance requests.Session dengan header standar peramban (anti-bot)."""
    session = requests.Session()
    headers = dict(DEFAULT_HEADERS)
    if custom_headers:
        headers.update(custom_headers)
    session.headers.update(headers)
    return session


def _is_bulk_rekrutmen_endpoint(url: str) -> bool:
    """Mendeteksi apakah URL adalah endpoint portal rekrutmen BKN 2026 (`/portal/api/spf`)."""
    lowered = url.strip().lower().rstrip("/")
    return "api-rekrutmen.bkn.go.id" in lowered or lowered.endswith("/portal/api/spf")


def _split_pendidikan_tokens(pendidikan_str: str) -> List[str]:
    """
    Memecah string `nama_pendidikan` berdasarkan pemisah `|` atau `/` di luar tanda kurung,
    persis mengikuti fungsi `_e(e)` pada bundel `DaftarFormasi.js` portal SSCASN 2026.
    """
    if not pendidikan_str:
        return []
    parts: List[str] = []
    depth = 0
    buf: List[str] = []
    for ch in pendidikan_str:
        if ch == "(":
            depth += 1
            buf.append(ch)
        elif ch == ")":
            depth = max(0, depth - 1)
            buf.append(ch)
        elif ch in ("|", "/") and depth == 0:
            token = "".join(buf).strip()
            if token:
                parts.append(token)
            buf = []
        else:
            buf.append(ch)
    tail = "".join(buf).strip()
    if tail:
        parts.append(tail)
    return parts


def _normalize_space_upper(text: str) -> str:
    return re.sub(r"\s+", " ", text.strip().upper())


def _split_jenjang_jurusan(text: str) -> Tuple[str, str]:
    norm = _normalize_space_upper(text)
    if " " not in norm:
        return norm, ""
    jenjang, jurusan = norm.split(" ", 1)
    return jenjang, jurusan.strip()


def matches_pendidikan_2026(row_pendidikan: str, user_query: str) -> bool:
    """
    Mencocokkan kualifikasi pendidikan persis mengikuti logika portal resmi SSCASN 2026:
    1. Jika jenjang + jurusan ditulis lengkap (misal `S-1 FISIKA`):
       - Harus cocok PERSIS pada salah satu item di `nama_pendidikan` (`S-1 FISIKA`), ATAU
       - `SEMUA JURUSAN` pada jenjang yang sama (`S-1 SEMUA JURUSAN`).
       - Tidak mencocokkan jurusan lain yang kebetulan mengandung kata mirip
         (misal `S-1 GEOFISIKA`, `S-1 TEKNIK FISIKA`, `S-1 PENDIDIKAN FISIKA` TIDAK ikut masuk).
    2. Jika pengguna hanya mengetik kata kunci tanpa jenjang (misal `FISIKA`), barulah melakukan
       pencarian kata kunci lintas jenjang.
    """
    clean_query = _normalize_space_upper(re.sub(r"\[\w+\]\s*$", "", user_query))
    if not clean_query or clean_query in ("SEMUA", "SEMUA KUALIFIKASI", "SEMUA KUALIFIKASI PENDIDIKAN"):
        return True

    if not row_pendidikan or row_pendidikan == "-":
        return False

    q_jenjang, q_jurusan = _split_jenjang_jurusan(clean_query)
    has_explicit_jenjang = q_jenjang in TINGKAT_PENDIDIKAN_MAP or q_jenjang.startswith(("S-", "D-", "SLTA", "SMA", "SMK"))

    tokens = _split_pendidikan_tokens(row_pendidikan)
    for tok in tokens:
        norm_tok = _normalize_space_upper(tok)
        if norm_tok == clean_query:
            return True

        t_jenjang, t_jurusan = _split_jenjang_jurusan(norm_tok)
        if has_explicit_jenjang:
            if t_jenjang == q_jenjang and (t_jurusan == "SEMUA JURUSAN" or q_jurusan == "SEMUA JURUSAN"):
                return True
        else:
            if clean_query in norm_tok:
                return True

    return False


def _request_json_with_retry(
    session: requests.Session,
    url: str,
    params: Optional[Dict[str, Any]] = None,
    timeout: Tuple[int, int] | int = (CONNECT_TIMEOUT_SECONDS, REQUEST_TIMEOUT_SECONDS),
    max_retries: int = MAX_RETRIES,
) -> Dict[str, Any]:
    """Melakukan HTTP GET dengan header anti-bot dan retry otomatis."""
    last_error: Optional[Exception] = None

    for attempt in range(1, max_retries + 1):
        try:
            response = session.get(url, params=params or None, timeout=timeout)

            if response.status_code in (429, 500, 502, 503, 504) and attempt < max_retries:
                backoff = min(2.0 * attempt + random.uniform(0.3, 0.9), 8.0)
                time.sleep(backoff)
                continue

            if response.status_code == 403:
                raise SSCASNFetchError(
                    "Akses ditolak oleh server BKN (HTTP 403 Forbidden). "
                    "Server mendeteksi pembatasan akses/WAF atau header Origin/Referer ditolak."
                )
            if response.status_code == 404:
                raise SSCASNFetchError(
                    f"Endpoint API tidak ditemukan (HTTP 404): {url}. "
                    "Pastikan URL Endpoint Formasi di 'Pengaturan lanjutan & API' menggunakan alamat terbaru: "
                    "`https://api-rekrutmen.bkn.go.id/portal/api/spf`."
                )

            response.raise_for_status()

            try:
                payload = response.json()
            except ValueError as exc:
                raise SSCASNFetchError(
                    "Respons dari server BKN bukan format JSON yang valid. "
                    "Kemungkinan portal sedang dalam pemeliharaan (maintenance)."
                ) from exc

            if not isinstance(payload, dict):
                raise SSCASNFetchError("Struktur JSON dari server BKN tidak dikenali.")

            return payload

        except SSCASNFetchError:
            raise
        except requests.exceptions.Timeout as exc:
            last_error = exc
            if attempt < max_retries:
                time.sleep(1.5 * attempt)
                continue
        except requests.exceptions.ConnectionError as exc:
            last_error = exc
            if attempt < max_retries:
                time.sleep(1.5 * attempt)
                continue
        except requests.exceptions.RequestException as exc:
            raise SSCASNFetchError(f"Terjadi kesalahan permintaan HTTP ke server BKN: {exc}") from exc

    if isinstance(last_error, requests.exceptions.Timeout):
        raise SSCASNFetchError(
            f"Koneksi ke server BKN melebihi batas waktu ({timeout} detik) setelah {max_retries} percobaan."
        )
    raise SSCASNFetchError(
        "Gagal terhubung ke server API SSCASN BKN. Periksa koneksi internet Anda atau aktifkan "
        "'Gunakan mode simulasi (demo offline)' pada Pengaturan lanjutan & API."
    )


def _fetch_bulk_2026_dataframe(
    spf_url: str,
    custom_headers: Optional[Dict[str, str]] = None,
    force_refresh: bool = False,
) -> Tuple[pd.DataFrame, List[str], bool]:
    """
    Menarik data formasi dari endpoint 2026 `https://api-rekrutmen.bkn.go.id/portal/api/spf`,
    langsung menormalisasi ke DataFrame hemat memori (dengan string interning), lalu membebaskan
    list dict JSON mentah (`gc.collect()`) agar hemat 60-75% RAM pada skala ratusan ribu formasi.
    Dilengkapi validasi domain *.bkn.go.id dan cooldown paksa tarik ulang 2 menit untuk keamanan publik.
    Mengembalikan (df_all, unique_pendidikan_tokens, from_cache).
    """
    global _LAST_FORCE_REFRESH_TS

    validated_url = validate_bkn_api_url(spf_url)
    now = time.time()

    with _CACHE_LOCK:
        cached = _BULK_DF_CACHE.get(validated_url)
        if cached is not None:
            ts, df_cached, pend_tokens = cached
            cache_valid = (now - ts < API_CACHE_TTL_SECONDS) and (not df_cached.empty)
            if cache_valid:
                if not force_refresh:
                    return df_cached, pend_tokens, True
                # Terapkan jeda cooldown agar pengunjung publik tidak bisa melakukan spam refresh ke server BKN
                if now - _LAST_FORCE_REFRESH_TS < FORCE_REFRESH_COOLDOWN_SECONDS:
                    return df_cached, pend_tokens, True

    session = _build_session(custom_headers)
    payload = _request_json_with_retry(session=session, url=validated_url, params=None)

    if payload.get("error") is True:
        raise SSCASNFetchError(str(payload.get("message") or "Server BKN mengembalikan status error."))

    raw_data = payload.get("data")
    if not isinstance(raw_data, list):
        records, _, _ = _extract_spf_records_and_total(payload)
    else:
        records = [r for r in raw_data if isinstance(r, dict)]

    df_normalized = normalize_formations_dataframe(raw_records=records, spf_url=validated_url)

    # Ekstrak satu kali seluruh token unik kualifikasi pendidikan untuk pencarian instan
    seen_tokens: set[str] = set()
    if "Kualifikasi Pendidikan" in df_normalized.columns:
        for raw_pend in df_normalized["Kualifikasi Pendidikan"].dropna().unique():
            s_pend = str(raw_pend)
            if s_pend and s_pend != "-":
                for tok in _split_pendidikan_tokens(s_pend):
                    norm_tok = _normalize_space_upper(tok)
                    if norm_tok:
                        seen_tokens.add(norm_tok)

    sorted_tokens = sorted(seen_tokens)

    sorted_instansi: List[str] = []
    if "Instansi" in df_normalized.columns:
        sorted_instansi = sorted(
            {
                str(v).strip()
                for v in df_normalized["Instansi"].dropna().unique()
                if str(v).strip() and str(v).strip() != "-"
            }
        )

    sorted_jabatan: List[str] = []
    if "Jabatan" in df_normalized.columns:
        sorted_jabatan = sorted(
            {
                str(v).strip()
                for v in df_normalized["Jabatan"].dropna().unique()
                if str(v).strip() and str(v).strip() != "-"
            }
        )

    # Bebaskan memori ratusan ribu dict JSON mentah segera
    del records
    del payload
    gc.collect()

    with _CACHE_LOCK:
        now_after = time.time()
        _BULK_DF_CACHE[validated_url] = (now_after, df_normalized, sorted_tokens)
        _BULK_TEXT_OPTIONS_CACHE[validated_url] = (now_after, sorted_instansi, sorted_jabatan)
        if force_refresh:
            _LAST_FORCE_REFRESH_TS = now_after

    return df_normalized, sorted_tokens, False


def get_available_instansi_jabatan_options(spf_url: str = DEFAULT_SPF_URL) -> Tuple[List[str], List[str]]:
    """
    Mengambil daftar unik Nama Instansi & Nama Jabatan dari cache data formasi BKN 2026
    tanpa melakukan panggilan jaringan tambahan bila cache sudah tersedia.
    """
    if not _is_bulk_rekrutmen_endpoint(spf_url):
        return [], []
    try:
        validated_url = validate_bkn_api_url(spf_url)
    except SSCASNFetchError:
        return [], []

    now = time.time()
    with _CACHE_LOCK:
        cached_opts = _BULK_TEXT_OPTIONS_CACHE.get(validated_url)
        if cached_opts is not None:
            ts, inst_list, jab_list = cached_opts
            if now - ts < API_CACHE_TTL_SECONDS:
                return inst_list, jab_list

    try:
        df_all, _, _ = _fetch_bulk_2026_dataframe(spf_url)
        with _CACHE_LOCK:
            cached_opts = _BULK_TEXT_OPTIONS_CACHE.get(validated_url)
            if cached_opts is not None:
                return cached_opts[1], cached_opts[2]
        inst_list = sorted(
            {str(v).strip() for v in df_all["Instansi"].dropna().unique() if str(v).strip() and str(v).strip() != "-"}
        ) if "Instansi" in df_all.columns else []
        jab_list = sorted(
            {str(v).strip() for v in df_all["Jabatan"].dropna().unique() if str(v).strip() and str(v).strip() != "-"}
        ) if "Jabatan" in df_all.columns else []
        return inst_list, jab_list
    except SSCASNFetchError:
        return [], []


def get_available_pendidikan_options(spf_url: str = DEFAULT_SPF_URL) -> List[str]:
    """
    Mengambil seluruh daftar unik kualifikasi pendidikan resmi dari data formasi BKN 2026
    (mengisi cache bersama 15 menit sekaligus) dengan fallback aman ke kamus preset lokal
    jika server sedang tidak terjangkau.
    """
    if _is_bulk_rekrutmen_endpoint(spf_url):
        try:
            _, pend_tokens, _ = _fetch_bulk_2026_dataframe(spf_url)
            if pend_tokens:
                return pend_tokens
        except SSCASNFetchError:
            pass
    return sorted(COMMON_PENDIDIKAN_PRESETS.keys())


def _infer_tingkat_codes(pendidikan_query: str) -> List[int]:
    normalized = pendidikan_query.strip().upper()
    for prefix, codes in TINGKAT_PENDIDIKAN_MAP.items():
        if normalized.startswith(prefix):
            return codes
    return [30, 35, 20, 15, 40]


def search_pendidikan_references(
    query: str,
    ref_url: str = DEFAULT_REF_PENDIDIKAN_URL,
    spf_url: str = DEFAULT_SPF_URL,
    timeout: int = 12,
    custom_headers: Optional[Dict[str, str]] = None,
) -> List[Dict[str, str]]:
    """
    Mencari daftar kualifikasi pendidikan resmi secara instan dari indeks token unik BKN.
    """
    cleaned = query.strip()
    if not cleaned:
        return []

    if cleaned.isdigit():
        return [{"kode": cleaned, "nama": f"Kode Referensi #{cleaned}"}]

    upper_query = _normalize_space_upper(cleaned)
    results: List[Dict[str, str]] = []

    # 1. Baca instan (< 2 ms) dari indeks token unik endpoint 2026
    if _is_bulk_rekrutmen_endpoint(spf_url):
        try:
            _, pend_tokens, _ = _fetch_bulk_2026_dataframe(spf_url, custom_headers=custom_headers)
            for norm_tok in pend_tokens:
                if upper_query in norm_tok:
                    results.append({"kode": "2026", "nama": norm_tok})
            if results:
                results.sort(key=lambda x: (0 if x["nama"] == upper_query else 1, len(x["nama"]), x["nama"]))
                return results[:50]
        except SSCASNFetchError:
            pass

    # 2. Fallback ke endpoint referensi legacy & preset lokal
    try:
        validated_ref_url = validate_bkn_api_url(ref_url)
    except SSCASNFetchError:
        validated_ref_url = ""

    seen_codes: set[str] = set()
    session = _build_session(custom_headers)
    tingkat_candidates = _infer_tingkat_codes(upper_query)

    network_failed = not bool(validated_ref_url)
    for tingkat in tingkat_candidates[:2]:
        if network_failed:
            break
        for params in (
            {"tingkat": tingkat, "nama": upper_query, "limit": 100},
            {"tingkat": tingkat, "nama": "null", "limit": 3000},
        ):
            try:
                resp = session.get(validated_ref_url, params=params, timeout=timeout)
                if resp.status_code != 200:
                    continue
                payload = resp.json()
                raw_items = _extract_reference_list(payload)
                if not raw_items:
                    continue

                for item in raw_items:
                    nama = str(item.get("nama") or item.get("pendidikan_nm") or item.get("label") or "").strip()
                    kode = str(item.get("cepat_kode") or item.get("kode_ref_pend") or item.get("id") or "").strip()
                    if kode and nama and upper_query in nama.upper() and kode not in seen_codes:
                        seen_codes.add(kode)
                        results.append({"kode": kode, "nama": nama})

                if results:
                    break
            except requests.exceptions.RequestException:
                network_failed = True
                break
            except ValueError:
                break
        if results:
            break

    for preset_nama, preset_kode in COMMON_PENDIDIKAN_PRESETS.items():
        if upper_query in preset_nama and preset_kode not in seen_codes:
            seen_codes.add(preset_kode)
            results.append({"kode": preset_kode, "nama": preset_nama})

    results.sort(key=lambda x: (0 if x["nama"].upper() == upper_query else 1, len(x["nama"])))
    return results


def resolve_pendidikan_code(
    pendidikan_input: str,
    manual_kode_override: str = "",
    ref_url: str = DEFAULT_REF_PENDIDIKAN_URL,
    custom_headers: Optional[Dict[str, str]] = None,
) -> Tuple[str, str]:
    """Menerjemahkan input Kualifikasi Pendidikan ke `(kode_ref_pend, label_pendidikan)` untuk API legacy."""
    if manual_kode_override.strip():
        kode = manual_kode_override.strip()
        label = pendidikan_input.strip() or f"Kode {kode}"
        return kode, label

    cleaned = pendidikan_input.strip()
    if not cleaned:
        return "", "Semua Kualifikasi Pendidikan"

    if cleaned.isdigit():
        return cleaned, f"Kode Referensi {cleaned}"

    bracket_match = re.search(r"\[(\w+)\]\s*$", cleaned)
    if bracket_match:
        kode = bracket_match.group(1)
        nama = cleaned[: bracket_match.start()].strip()
        return kode, nama

    matches = search_pendidikan_references(
        query=cleaned,
        ref_url=ref_url,
        spf_url="",
        custom_headers=custom_headers,
    )
    if matches:
        return matches[0]["kode"], matches[0]["nama"]

    upper = cleaned.upper()
    if upper in COMMON_PENDIDIKAN_PRESETS:
        return COMMON_PENDIDIKAN_PRESETS[upper], upper

    return "", cleaned


def _extract_reference_list(payload: Any) -> List[Dict[str, Any]]:
    if isinstance(payload, list):
        return [x for x in payload if isinstance(x, dict)]
    if isinstance(payload, dict):
        data = payload.get("data")
        if isinstance(data, list):
            return [x for x in data if isinstance(x, dict)]
        if isinstance(data, dict):
            for key in ("data", "current_data", "items", "referensi"):
                nested = data.get(key)
                if isinstance(nested, list):
                    return [x for x in nested if isinstance(x, dict)]
    return []


def _extract_spf_records_and_total(payload: Dict[str, Any]) -> Tuple[List[Dict[str, Any]], Optional[int], Optional[int]]:
    data_node = payload.get("data")

    if isinstance(data_node, list):
        total = payload.get("total")
        return data_node, int(total) if isinstance(total, (int, str)) and str(total).isdigit() else len(data_node), None

    if isinstance(data_node, dict):
        records: List[Dict[str, Any]] = []
        for list_key in ("data", "current_data", "items", "rows", "formasi"):
            candidate = data_node.get(list_key)
            if isinstance(candidate, list):
                records = [r for r in candidate if isinstance(r, dict)]
                break

        meta = data_node.get("page") or data_node.get("meta") or payload.get("meta") or {}
        total_val: Optional[int] = None
        per_page_val: Optional[int] = None

        if isinstance(meta, dict):
            raw_total = meta.get("total") or meta.get("total_data") or meta.get("count")
            if raw_total is not None and str(raw_total).isdigit():
                total_val = int(raw_total)
            raw_per_page = meta.get("per_page") or meta.get("limit") or meta.get("size")
            if raw_per_page is not None and str(raw_per_page).isdigit():
                per_page_val = int(raw_per_page)

        if total_val is None:
            top_total = data_node.get("total") or payload.get("total")
            if top_total is not None and str(top_total).isdigit():
                total_val = int(top_total)

        return records, total_val, per_page_val

    return [], 0, None


def _safe_int(value: Any, default: int = 0) -> int:
    if value is None or value == "":
        return default
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, (int, float)):
        return int(value)
    cleaned = re.sub(r"[^\d\-]", "", str(value))
    if cleaned in ("", "-"):
        return default
    try:
        return int(cleaned)
    except ValueError:
        return default


def _clean_html_text(raw_text: str) -> str:
    """Membersihkan tag HTML (<br>, <p>, <li>, dll.) dari teks persyaratan BKN."""
    if not raw_text:
        return ""
    text = re.sub(r"<\s*br\s*/?\s*>", " ", raw_text, flags=re.IGNORECASE)
    text = re.sub(r"</\s*(p|li|div)\s*>", " ", text, flags=re.IGNORECASE)
    text = re.sub(r"<[^>]+>", "", text)
    text = html.unescape(text)
    return re.sub(r"\s+", " ", text).strip()


def _format_persyaratan_administrasi(rec: Dict[str, Any], jenis_formasi_str: str) -> str:
    """
    Mengekstrak dan memformat daftar Persyaratan Administrasi per formasi
    (mengikuti aturan portal resmi SSCASN 2026 termasuk tambahan otomatis STR Nakes & Disabilitas,
    serta mendukung skema `syarat` pada API legacy).
    """
    items: List[Tuple[str, str]] = []  # (badge_status, uraian_dokumen)

    raw_persyaratan = rec.get("persyaratan")
    if isinstance(raw_persyaratan, list):
        for p in raw_persyaratan:
            if not isinstance(p, dict):
                continue
            nama = _clean_html_text(str(p.get("nama") or ""))
            if not nama:
                continue
            jf_nama = str(p.get("jenis_formasi_nama") or "").strip()
            wajib_lbl = str(p.get("wajib_label") or "").strip()
            is_mandatory = str(p.get("mandatory") or "").strip() in ("1", "True", "true")

            if jf_nama:
                status = f"WAJIB ({jf_nama})"
            elif wajib_lbl:
                status = wajib_lbl.upper()
            elif is_mandatory:
                status = "WAJIB"
            else:
                status = "OPSIONAL"
            items.append((status, nama))

    # Aturan injeksi otomatis dari DaftarFormasi.js portal resmi SSCASN 2026
    if str(rec.get("is_butuh_str") or "").strip() == "1":
        items.append(
            (
                "WAJIB (SE DIRJEN SDM KESEHATAN HK.02.02/F/4023/2026)",
                "Surat Tanda Register (STR) Tenaga Kesehatan",
            )
        )
    if jenis_formasi_str.upper() == "PENYANDANG DISABILITAS":
        items.append(
            (
                "WAJIB (PENYANDANG DISABILITAS)",
                "Surat Keterangan Disabilitas dari Unit Kesehatan Pemerintah + Surat Disabilitas",
            )
        )
        items.append(
            (
                "WAJIB (PENYANDANG DISABILITAS)",
                "Link Video Disabilitas",
            )
        )

    # Dukungan skema legacy (`syarat`)
    if not items and isinstance(rec.get("syarat"), list):
        for s in rec["syarat"]:
            if not isinstance(s, dict):
                continue
            nama_s = _clean_html_text(str(s.get("syarat") or ""))
            if not nama_s:
                continue
            mand_raw = s.get("is_mandatory")
            is_mand = mand_raw in (1, "1", True, "\x01")
            items.append(("WAJIB" if is_mand else "OPSIONAL", nama_s))

    if not items:
        return "-"

    lines = [
        f"{idx}. [{status}] {uraian}" if status != "OPSIONAL" else f"{idx}. {uraian}"
        for idx, (status, uraian) in enumerate(items, start=1)
    ]
    return "\n".join(lines)


def normalize_formations_dataframe(
    raw_records: List[Dict[str, Any]],
    fallback_pendidikan: str = "",
    spf_url: str = DEFAULT_SPF_URL,
) -> pd.DataFrame:
    """
    Mengubah list JSON mentah dari API BKN (mendukung skema 2026 `api-rekrutmen.bkn.go.id`
    maupun skema legacy `api-sscasn.bkn.go.id`) menjadi DataFrame terstandarisasi.
    """
    if not raw_records:
        return pd.DataFrame(columns=DISPLAY_COLUMNS)

    normalized_rows: List[Dict[str, Any]] = []
    is_2026 = _is_bulk_rekrutmen_endpoint(spf_url)
    req_cache: Dict[Tuple[Any, ...], str] = {}

    for rec in raw_records:
        formasi_id = str(rec.get("id") or rec.get("formasi_id") or "").strip()
        jenis_formasi_str = str(rec.get("jenis_formasi") or rec.get("formasi_nm") or "-").strip()

        disable_raw = rec.get("is_disabilitas") if "is_disabilitas" in rec else rec.get("disable")
        if (
            str(disable_raw).strip() in ("1", "true", "True", "YA", "Ya")
            or "DISABILITAS" in jenis_formasi_str.upper()
        ):
            ramah_disabilitas = "Ya"
        else:
            ramah_disabilitas = "Tidak"

        pendidikan_val = str(
            rec.get("nama_pendidikan")
            or rec.get("pendidikan_nm")
            or rec.get("kualifikasi_pendidikan")
            or fallback_pendidikan
            or "-"
        ).strip()

        usia_min = rec.get("usia_min")
        usia_max = rec.get("usia_max")
        if usia_min is not None and usia_max is not None:
            rentang_usia = f"{usia_min} - {usia_max} thn"
        elif usia_min is not None or usia_max is not None:
            rentang_usia = f"{usia_min or usia_max} thn"
        else:
            rentang_usia = "-"

        raw_req_list = rec.get("persyaratan")
        req_key = (
            jenis_formasi_str,
            rec.get("is_butuh_str"),
            tuple(
                (p.get("id"), p.get("mandatory"), p.get("jenis_formasi_nama"))
                for p in raw_req_list
                if isinstance(p, dict)
            )
            if isinstance(raw_req_list, list)
            else None,
        )
        if req_key[2] is not None and req_key in req_cache:
            persyaratan_formatted = req_cache[req_key]
        else:
            persyaratan_formatted = sys.intern(_format_persyaratan_administrasi(rec, jenis_formasi_str))
            if req_key[2] is not None:
                req_cache[req_key] = persyaratan_formatted

        jobdesc_str = sys.intern(str(rec.get("jobdesc") or "-").strip())

        row: Dict[str, Any] = {
            COLUMN_MAPPING["formasi_id"]: formasi_id,
            COLUMN_MAPPING["nama_event"]: sys.intern(str(rec.get("nama_event") or "Seleksi CASN").strip()),
            COLUMN_MAPPING["ins_nm"]: sys.intern(str(rec.get("instansi") or rec.get("ins_nm") or "-").strip()),
            COLUMN_MAPPING["jp_nama"]: sys.intern(str(rec.get("jenis_pengadaan") or rec.get("jp_nama") or "-").strip()),
            COLUMN_MAPPING["formasi_nm"]: sys.intern(jenis_formasi_str),
            COLUMN_MAPPING["jabatan_nm"]: sys.intern(str(rec.get("nama_jabatan") or rec.get("jabatan_nm") or "-").strip()),
            COLUMN_MAPPING["lokasi_nm"]: sys.intern(str(rec.get("lokasi_formasi") or rec.get("lokasi_nm") or "-").strip()),
            COLUMN_MAPPING["pendidikan_nm"]: sys.intern(pendidikan_val),
            COLUMN_MAPPING["jumlah_formasi"]: _safe_int(
                rec.get("jumlah") if "jumlah" in rec else rec.get("jumlah_formasi"), 0
            ),
            COLUMN_MAPPING["gaji_min"]: _safe_int(
                rec.get("penghasilan_min") if "penghasilan_min" in rec else rec.get("gaji_min"), 0
            ),
            COLUMN_MAPPING["gaji_max"]: _safe_int(
                rec.get("penghasilan_max") if "penghasilan_max" in rec else rec.get("gaji_max"), 0
            ),
            COLUMN_MAPPING["rentang_usia"]: sys.intern(rentang_usia),
            COLUMN_MAPPING["jumlah_ms"]: _safe_int(rec.get("jumlah_ms"), 0),
            COLUMN_MAPPING["disable"]: sys.intern(ramah_disabilitas),
            COLUMN_MAPPING["jobdesc"]: jobdesc_str,
            COLUMN_MAPPING["persyaratan"]: persyaratan_formatted,
        }
        normalized_rows.append(row)

    df = pd.DataFrame(normalized_rows)
    ordered_cols = [c for c in DISPLAY_COLUMNS if c in df.columns]
    extra_cols = [c for c in df.columns if c not in ordered_cols]
    df = df[ordered_cols + extra_cols]
    if "ID Formasi" in df.columns:
        df = df.drop_duplicates(subset=["ID Formasi"], keep="first").reset_index(drop=True)
    return df


def apply_post_fetch_filters(
    df: pd.DataFrame,
    pendidikan_query: str = "",
    filter_pendidikan_client_side: bool = False,
    jenis_pengadaan: str = "Semua Pengadaan",
    jenis_formasi: str = "Semua Jenis Formasi",
    instansi_keyword: str = "",
    jabatan_keyword: str = "",
) -> pd.DataFrame:
    """
    Menyaring hasil DataFrame menggunakan pencocokan nilai unik (unique-value deduplication)
    agar tetap selesai dalam < 50 ms bahkan untuk 200.000 - 300.000+ formasi.
    """
    if df.empty:
        return df

    mask = pd.Series(True, index=df.index)

    if filter_pendidikan_client_side and pendidikan_query.strip():
        clean_q = re.sub(r"\[\w+\]\s*$", "", pendidikan_query).strip()
        if clean_q:
            unique_pends = df["Kualifikasi Pendidikan"].dropna().unique()
            matched_pends = {u for u in unique_pends if matches_pendidikan_2026(str(u), clean_q)}
            mask &= df["Kualifikasi Pendidikan"].isin(matched_pends)

    if jenis_pengadaan and jenis_pengadaan != "Semua Pengadaan":
        jp_upper = jenis_pengadaan.upper()
        uniq_jp = df["Jenis Pengadaan"].dropna().unique()
        if jp_upper == "CPNS":
            hit_jp = {u for u in uniq_jp if "CPNS" in str(u).upper()}
        elif "GURU" in jp_upper:
            hit_jp = {u for u in uniq_jp if "GURU" in str(u).upper()}
        elif "KESEHATAN" in jp_upper:
            hit_jp = {u for u in uniq_jp if "KESEHATAN" in str(u).upper() or "NAKES" in str(u).upper()}
        elif "TEKNIS" in jp_upper:
            hit_jp = {u for u in uniq_jp if "TEKNIS" in str(u).upper()}
        else:
            hit_jp = set(uniq_jp)
        mask &= df["Jenis Pengadaan"].isin(hit_jp)

    formasi_pattern = JENIS_FORMASI_OPTIONS.get(jenis_formasi, "")
    if formasi_pattern:
        if formasi_pattern == "DISABILITAS":
            cond_formasi = df["Jenis Formasi"].astype(str).str.upper().str.contains("DISABILITAS", na=False)
            cond_flag = df["Ramah Disabilitas"].eq("Ya")
            mask &= cond_formasi | cond_flag
        else:
            regex_pat = re.compile(formasi_pattern, re.IGNORECASE)
            uniq_jf = df["Jenis Formasi"].dropna().unique()
            hit_jf = {u for u in uniq_jf if regex_pat.search(str(u))}
            mask &= df["Jenis Formasi"].isin(hit_jf)

    if instansi_keyword.strip():
        kw_low = instansi_keyword.strip().lower()
        uniq_ins = df["Instansi"].dropna().unique()
        hit_ins = {u for u in uniq_ins if kw_low in str(u).lower()}
        mask &= df["Instansi"].isin(hit_ins)

    if jabatan_keyword.strip():
        kw_low = jabatan_keyword.strip().lower()
        uniq_jab = df["Jabatan"].dropna().unique()
        hit_jab = {u for u in uniq_jab if kw_low in str(u).lower()}
        mask &= df["Jabatan"].isin(hit_jab)

    return df.loc[mask].reset_index(drop=True)


def fetch_formations_paginated(
    pendidikan_query: str = "",
    jenis_pengadaan: str = "Semua Pengadaan",
    jenis_formasi: str = "Semua Jenis Formasi",
    instansi_keyword: str = "",
    jabatan_keyword: str = "",
    spf_url: str = DEFAULT_SPF_URL,
    ref_pendidikan_url: str = DEFAULT_REF_PENDIDIKAN_URL,
    manual_kode_pend: str = "",
    min_delay: float = MIN_DELAY_SECONDS,
    max_delay: float = MAX_DELAY_SECONDS,
    max_pages: int = 0,
    extra_params: Optional[Dict[str, Any]] = None,
    custom_headers: Optional[Dict[str, str]] = None,
    demo_mode: bool = False,
    force_refresh: bool = False,
    progress_callback: Optional[ProgressCallback] = None,
) -> Tuple[pd.DataFrame, Dict[str, Any]]:
    """
    Menarik data formasi dari API BKN:
    - Otomatis mendukung endpoint live 2026 (`https://api-rekrutmen.bkn.go.id/portal/api/spf`)
    - Sekaligus mendukung endpoint paginasi (`?offset=0, 10, ...`) dengan polite delay
    - Serta mode simulasi offline (`demo_mode=True`).
    """
    start_time = time.time()

    if demo_mode:
        df_demo, meta_demo = _fetch_demo_formations(
            pendidikan_query=pendidikan_query,
            jenis_pengadaan=jenis_pengadaan,
            jenis_formasi=jenis_formasi,
            instansi_keyword=instansi_keyword,
            jabatan_keyword=jabatan_keyword,
            progress_callback=progress_callback,
        )
        meta_demo["elapsed_seconds"] = round(time.time() - start_time, 2)
        return df_demo, meta_demo

    validated_spf_url = validate_bkn_api_url(spf_url)

    # JALUR 1: Endpoint Live SSCASN BKN 2026 (`https://api-rekrutmen.bkn.go.id/portal/api/spf`)
    if _is_bulk_rekrutmen_endpoint(validated_spf_url) and not manual_kode_pend.strip() and not extra_params:
        if progress_callback:
            progress_callback(
                PaginationProgress(
                    current_page=1,
                    total_pages=1,
                    fetched_records=0,
                    total_records=None,
                    offset=0,
                    message="Menghubungi endpoint live BKN 2026 (api-rekrutmen.bkn.go.id)...",
                )
            )

        df_all, _, from_cache = _fetch_bulk_2026_dataframe(
            spf_url=spf_url,
            custom_headers=custom_headers,
            force_refresh=force_refresh,
        )

        if progress_callback:
            cache_note = " (memori cache 15 mnt)" if from_cache else ""
            progress_callback(
                PaginationProgress(
                    current_page=1,
                    total_pages=1,
                    fetched_records=len(df_all),
                    total_records=len(df_all),
                    offset=0,
                    message=f"Berhasil menarik {len(df_all):,} total formasi nasional BKN 2026{cache_note}. Menyaring kualifikasi...",
                )
            )

        clean_pend_label = re.sub(r"\[\w+\]\s*$", "", pendidikan_query).strip() or "Semua Kualifikasi Pendidikan"
        df_filtered = apply_post_fetch_filters(
            df=df_all,
            pendidikan_query=clean_pend_label if clean_pend_label != "Semua Kualifikasi Pendidikan" else "",
            filter_pendidikan_client_side=bool(pendidikan_query.strip()),
            jenis_pengadaan=jenis_pengadaan,
            jenis_formasi=jenis_formasi,
            instansi_keyword=instansi_keyword,
            jabatan_keyword=jabatan_keyword,
        )

        metadata: Dict[str, Any] = {
            "pendidikan_input": pendidikan_query.strip() or "Semua Kualifikasi",
            "resolved_pendidikan": clean_pend_label.upper(),
            "kode_ref_pend": "LIVE-2026 (termasuk SEMUA JURUSAN sejenjang)",
            "jenis_pengadaan": jenis_pengadaan,
            "jenis_formasi": jenis_formasi,
            "instansi_keyword": instansi_keyword,
            "jabatan_keyword": jabatan_keyword,
            "raw_fetched_count": len(df_all),
            "filtered_count": len(df_filtered),
            "pages_fetched": 1,
            "demo_mode": False,
            "from_cache": from_cache,
            "elapsed_seconds": round(time.time() - start_time, 2),
        }
        return df_filtered, metadata

    # JALUR 2: Endpoint Paginasi (`/portal/spf?kode_ref_pend=...&offset=...`)
    validated_ref_url = validate_bkn_api_url(ref_pendidikan_url) if ref_pendidikan_url.strip() else DEFAULT_REF_PENDIDIKAN_URL
    kode_ref_pend, resolved_pendidikan_label = resolve_pendidikan_code(
        pendidikan_input=pendidikan_query,
        manual_kode_override=manual_kode_pend,
        ref_url=validated_ref_url,
        custom_headers=custom_headers,
    )

    if pendidikan_query.strip() and not kode_ref_pend:
        raise SSCASNFetchError(
            f"Kualifikasi pendidikan '{pendidikan_query}' belum dapat diterjemahkan ke kode referensi numerik. "
            "Gunakan URL API 2026 (`https://api-rekrutmen.bkn.go.id/portal/api/spf`) atau isi kode_ref_pend manual."
        )

    pengadaan_kd = JENIS_PENGADAAN_OPTIONS.get(jenis_pengadaan, "")
    session = _build_session(custom_headers)

    all_records: List[Dict[str, Any]] = []
    seen_ids: set[str] = set()
    offset = 0
    page_num = 0
    total_records: Optional[int] = None
    step_size = DEFAULT_PAGE_SIZE

    while True:
        page_num += 1
        params: Dict[str, Any] = {"offset": offset}
        if kode_ref_pend:
            params["kode_ref_pend"] = kode_ref_pend
        if pengadaan_kd:
            params["pengadaan_kd"] = pengadaan_kd
        if extra_params:
            params.update(extra_params)

        payload = _request_json_with_retry(session=session, url=validated_spf_url, params=params)
        records, reported_total, reported_per_page = _extract_spf_records_and_total(payload)

        if reported_total is not None:
            total_records = reported_total
        if reported_per_page and reported_per_page > 0:
            step_size = reported_per_page
        elif records and page_num == 1:
            step_size = max(len(records), DEFAULT_PAGE_SIZE)

        if not records:
            if page_num == 1 and progress_callback:
                progress_callback(
                    PaginationProgress(
                        current_page=1,
                        total_pages=1,
                        fetched_records=0,
                        total_records=0,
                        offset=0,
                        message="Tidak ada formasi yang cocok pada endpoint API.",
                    )
                )
            break

        new_items = 0
        for item in records:
            fid = str(item.get("formasi_id") or item.get("id") or "")
            if fid and fid in seen_ids:
                continue
            if fid:
                seen_ids.add(fid)
            all_records.append(item)
            new_items += 1

        est_total_pages: Optional[int] = None
        if total_records is not None and step_size > 0:
            est_total_pages = max(1, (total_records + step_size - 1) // step_size)

        if progress_callback:
            total_str = f" dari {total_records:,}" if total_records is not None else ""
            page_str = f"/{est_total_pages}" if est_total_pages is not None else ""
            progress_callback(
                PaginationProgress(
                    current_page=page_num,
                    total_pages=est_total_pages,
                    fetched_records=len(all_records),
                    total_records=total_records,
                    offset=offset,
                    message=f"Halaman {page_num}{page_str} — Berhasil menarik {len(all_records):,}{total_str} formasi...",
                )
            )

        if new_items == 0:
            break
        if total_records is not None and len(all_records) >= total_records:
            break
        if len(records) < step_size and total_records is None:
            break
        if max_pages > 0 and page_num >= max_pages:
            break

        offset += len(records)
        delay = random.uniform(min(min_delay, max_delay), max(min_delay, max_delay))
        if delay > 0:
            time.sleep(delay)

    df_all = normalize_formations_dataframe(
        raw_records=all_records,
        fallback_pendidikan=resolved_pendidikan_label,
        spf_url=validated_spf_url,
    )
    df_filtered = apply_post_fetch_filters(
        df=df_all,
        jenis_pengadaan=jenis_pengadaan,
        jenis_formasi=jenis_formasi,
        instansi_keyword=instansi_keyword,
        jabatan_keyword=jabatan_keyword,
    )

    metadata = {
        "pendidikan_input": pendidikan_query.strip() or "Semua Kualifikasi",
        "resolved_pendidikan": resolved_pendidikan_label,
        "kode_ref_pend": kode_ref_pend or "-",
        "jenis_pengadaan": jenis_pengadaan,
        "jenis_formasi": jenis_formasi,
        "instansi_keyword": instansi_keyword,
        "jabatan_keyword": jabatan_keyword,
        "raw_fetched_count": len(df_all),
        "filtered_count": len(df_filtered),
        "pages_fetched": page_num,
        "demo_mode": False,
        "elapsed_seconds": round(time.time() - start_time, 2),
    }
    return df_filtered, metadata


def fetch_formations_generator(
    **kwargs: Any,
) -> Generator[PaginationProgress | Tuple[pd.DataFrame, Dict[str, Any]], None, None]:
    events: List[PaginationProgress] = []
    df, meta = fetch_formations_paginated(progress_callback=events.append, **kwargs)
    for ev in events:
        yield ev
    yield df, meta


def _fetch_demo_formations(
    pendidikan_query: str = "",
    jenis_pengadaan: str = "Semua Pengadaan",
    jenis_formasi: str = "Semua Jenis Formasi",
    instansi_keyword: str = "",
    jabatan_keyword: str = "",
    progress_callback: Optional[ProgressCallback] = None,
) -> Tuple[pd.DataFrame, Dict[str, Any]]:
    """Menghasilkan dataset simulasi CASN realistis lengkap dengan simulasi progres paginasi."""
    label_pend = pendidikan_query.strip().upper() or "S-1 FISIKA | S-1 ANTROPOLOGI SOSIAL"

    sample_templates = [
        ("Badan Riset dan Inovasi Nasional (BRIN)", "CPNS", "UMUM", "PENELITI AHLI PERTAMA", "BRIN | KST Cisitu Bandung", 6, 18, 8500000, 14200000, "1"),
        ("Badan Riset dan Inovasi Nasional (BRIN)", "CPNS", "LULUSAN TERBAIK", "PEREKAYASA AHLI PERTAMA", "BRIN | KST Serpong Tangerang Selatan", 3, 5, 8500000, 14200000, "0"),
        ("Kementerian Keuangan", "CPNS", "UMUM", "PRANATA KOMPUTER AHLI PERTAMA", "Kemenkeu | Direktorat Jenderal Pajak - Jakarta Pusat", 12, 145, 11200000, 18950000, "1"),
        ("Kementerian Keuangan", "CPNS", "LULUSAN TERBAIK", "ANALIS KEBIJAKAN AHLI PERTAMA", "Kemenkeu | Badan Kebijakan Fiskal - DKI Jakarta", 4, 29, 11200000, 18950000, "1"),
        ("Badan Kepegawaian Negara (BKN)", "CPNS", "UMUM", "PRANATA KOMPUTER AHLI PERTAMA", "BKN | Deputi Bidang Sistem Informasi Kepegawaian", 8, 64, 7800000, 11500000, "1"),
        ("Badan Meteorologi, Klimatologi, dan Geofisika (BMKG)", "CPNS", "UMUM", "PENGAMAT METEOROLOGI DAN GEOFISIKA AHLI PERTAMA", "BMKG | Stasiun Geofisika Kelas I Tangerang", 5, 22, 7200000, 10800000, "0"),
        ("Badan Meteorologi, Klimatologi, dan Geofisika (BMKG)", "CPNS", "PUTRA/PUTRI PAPUA", "PENGAMAT METEOROLOGI DAN GEOFISIKA AHLI PERTAMA", "BMKG | Stasiun Meteorologi Kelas I Sentani Jayapura", 2, 4, 7200000, 10800000, "0"),
        ("Kementerian Komunikasi dan Digital", "CPNS", "UMUM", "MANGGALA INFORMATIKA AHLI PERTAMA", "Kemkomdigi | Direktorat Keamanan Siber", 9, 87, 8400000, 13100000, "1"),
        ("Kementerian Komunikasi dan Digital", "CPNS", "PENYANDANG DISABILITAS", "PRANATA KOMPUTER AHLI PERTAMA", "Kemkomdigi | Pusat Data dan Sarana Informatika", 2, 6, 8400000, 13100000, "1"),
        ("Badan Siber dan Sandi Negara (BSSN)", "CPNS", "UMUM", "SANDIMAN AHLI PERTAMA", "BSSN | Depok Jawa Barat", 10, 92, 8100000, 12600000, "0"),
        ("Badan Pusat Statistik (BPS)", "CPNS", "UMUM", "STATISTISI AHLI PERTAMA", "BPS | BPS Kota Bandung", 4, 38, 7900000, 11800000, "1"),
        ("Badan Pusat Statistik (BPS)", "CPNS", "PUTRA/PUTRI KALIMANTAN", "PRANATA KOMPUTER AHLI PERTAMA", "BPS | BPS Kota Balikpapan", 2, 9, 7900000, 11800000, "1"),
        ("Pemerintah Provinsi DKI Jakarta", "CPNS", "UMUM", "PRANATA KOMPUTER AHLI PERTAMA", "Pemprov DKI Jakarta | Unit Pengelola Jakarta Smart City", 7, 163, 13500000, 21500000, "1"),
        ("Pemerintah Provinsi Jawa Barat", "CPNS", "UMUM", "ANALIS DATA ILMIAH AHLI PERTAMA", "Pemprov Jawa Barat | Diskominfo Jabar", 3, 44, 8200000, 13900000, "1"),
        ("Pemerintah Kota Surabaya", "CPNS", "UMUM", "PENGAWAS PENYELENGGARAAN URUSAN PEMERINTAHAN DAERAH AHLI PERTAMA", "Pemkot Surabaya | Inspektorat Daerah", 5, 51, 7600000, 12400000, "1"),
        ("Kementerian Pendidikan Tinggi, Sains, dan Teknologi", "CPNS", "UMUM", "DOSEN ASISTEN AHLI", "Kemdiktisaintek | Institut Teknologi Bandung - FMIPA", 4, 19, 6900000, 11200000, "1"),
        ("Kementerian Energi dan Sumber Daya Mineral (ESDM)", "CPNS", "UMUM", "PENYELIDIK BUMI AHLI PERTAMA", "Kementerian ESDM | Badan Geologi Bandung", 6, 34, 8600000, 13400000, "0"),
        ("Otorita Ibu Kota Nusantara (OIKN)", "CPNS", "PUTRA/PUTRI KALIMANTAN", "PERENCANA AHLI PERTAMA", "OIKN | Nusantara Kalimantan Timur", 5, 27, 9800000, 16500000, "1"),
        ("Badan Pengawasan Keuangan dan Pembangunan (BPKP)", "PPPK Teknis", "UMUM", "AUDITOR AHLI PERTAMA", "BPKP | Perwakilan DI Yogyakarta", 4, 41, 8300000, 12900000, "1"),
        ("Pemerintah Provinsi Jawa Tengah", "PPPK Guru", "UMUM", "GURU AHLI PERTAMA - GURU FISIKA", "Pemprov Jawa Tengah | SMAN 1 Semarang", 3, 14, 5200000, 7800000, "1"),
        ("Kementerian Kesehatan", "PPPK Tenaga Kesehatan", "UMUM", "FISIKAWAN MEDIS AHLI PERTAMA", "Kemenkes | RSUPN Dr. Cipto Mangunkusumo", 3, 11, 7400000, 11900000, "0"),
        ("Lembaga Kebijakan Pengadaan Barang/Jasa Pemerintah (LKPP)", "CPNS", "UMUM", "PENGELOLA PENGADAAN BARANG/JASA AHLI PERTAMA", "LKPP | Direktorat Pasar Digital Pengadaan", 5, 48, 8800000, 13700000, "1"),
        ("Kementerian Perhubungan", "CPNS", "UMUM", "PRANATA KOMPUTER AHLI PERTAMA", "Kemenhub | Pusat Data dan Teknologi Informasi", 4, 39, 7700000, 11600000, "1"),
        ("Pemerintah Kabupaten Sleman", "CPNS", "PENYANDANG DISABILITAS", "ANALIS SUMBER DAYA MANUSIA APARATUR AHLI PERTAMA", "Pemkab Sleman | BKPP DI Yogyakarta", 1, 3, 5400000, 8200000, "1"),
    ]

    raw_records: List[Dict[str, Any]] = []
    for idx, tpl in enumerate(sample_templates, start=1):
        raw_records.append(
            {
                "id": f"demo-2026-{idx:04d}-bkn-sscasn",
                "nama_event": "Simulasi Seleksi CASN Nasional 2026",
                "instansi": tpl[0],
                "jenis_pengadaan": tpl[1],
                "jenis_formasi": tpl[2],
                "nama_jabatan": tpl[3],
                "lokasi_formasi": tpl[4],
                "nama_pendidikan": label_pend,
                "jumlah": tpl[5],
                "jumlah_ms": tpl[6],
                "penghasilan_min": tpl[7],
                "penghasilan_max": tpl[8],
                "usia_min": 18,
                "usia_max": 35,
                "is_disabilitas": tpl[9],
                "jobdesc": "Melaksanakan analisis, pengembangan, pemantauan, dan evaluasi tugas teknis fungsional sesuai ketentuan peraturan perundang-undangan.",
                "persyaratan": [
                    {
                        "id": f"req-1-{idx}",
                        "nama": "Transkrip nilai asli (bukan hasil legalisir) yang memuat informasi Indeks Prestasi Kumulatif (IPK) serta sertifikat/tangkapan layar akreditasi perguruan tinggi dan program studi dari PDDIKTI/BAN-PT.",
                        "mandatory": 1,
                    },
                    {
                        "id": f"req-2-{idx}",
                        "nama": "Scan berwarna Surat Lamaran dan Surat Pernyataan yang ditandatangani serta dibubuhi e-meterai Rp 10.000,-.",
                        "mandatory": 1,
                    },
                    {
                        "id": f"req-3-{idx}",
                        "nama": "Sertifikat Kompetensi / Sertifikat Penguasaan Bahasa Inggris (TOEFL/IELTS) sebagai dokumen pendukung.",
                        "mandatory": 0,
                    },
                ],
            }
        )

    total_pages = 3
    chunk_size = 8
    for p in range(1, total_pages + 1):
        time.sleep(0.15)
        fetched = min(p * chunk_size, len(raw_records))
        if progress_callback:
            progress_callback(
                PaginationProgress(
                    current_page=p,
                    total_pages=total_pages,
                    fetched_records=fetched,
                    total_records=len(raw_records),
                    offset=(p - 1) * chunk_size,
                    message=f"[Mode Simulasi] Halaman {p}/{total_pages} — Memuat {fetched} dari {len(raw_records)} formasi contoh...",
                )
            )

    df_all = normalize_formations_dataframe(raw_records, fallback_pendidikan=label_pend, spf_url=DEFAULT_SPF_URL)
    df_filtered = apply_post_fetch_filters(
        df=df_all,
        jenis_pengadaan=jenis_pengadaan,
        jenis_formasi=jenis_formasi,
        instansi_keyword=instansi_keyword,
        jabatan_keyword=jabatan_keyword,
    )
    meta = {
        "pendidikan_input": pendidikan_query.strip() or label_pend,
        "resolved_pendidikan": label_pend,
        "kode_ref_pend": "DEMO-SIMULASI",
        "jenis_pengadaan": jenis_pengadaan,
        "jenis_formasi": jenis_formasi,
        "instansi_keyword": instansi_keyword,
        "jabatan_keyword": jabatan_keyword,
        "raw_fetched_count": len(df_all),
        "filtered_count": len(df_filtered),
        "pages_fetched": total_pages,
        "demo_mode": True,
    }
    return df_filtered, meta
