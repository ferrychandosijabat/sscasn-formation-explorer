"""
SSCASN Interactive Formation Explorer & Custom Exporter
Antarmuka utama berbasis Streamlit untuk mencari, menyaring di sisi klien,
memilih baris formasi (shortlist), dan mengekspor data formasi CASN/CPNS/PPPK
ke format CSV, Excel (.xlsx), dan JSON.
"""

from __future__ import annotations

import importlib
import importlib.util
import json
import math
import re
import sys
import threading
import time
import uuid
from pathlib import Path
from typing import Any, Callable, Dict, List, Tuple

import pandas as pd
from pandas.io.formats.style import Styler
import streamlit as st
from streamlit.typing import DataframeState

# Pastikan direktori modul `src/` berada di urutan pertama sys.path.
# Catatan penting Streamlit Cloud: saat `src/app.py` menjadi main module, LocalSourcesWatcher
# melacak modul sejajar sebagai `config`, `exporter`, dan `fetcher` (bukan `src.config`).
_THIS_DIR = Path(__file__).resolve().parent
if str(_THIS_DIR) not in sys.path:
    sys.path.insert(0, str(_THIS_DIR))

_IMPORT_LOCK = getattr(sys, "_sscasn_import_lock", None)
if _IMPORT_LOCK is None:
    _IMPORT_LOCK = threading.RLock()
    setattr(sys, "_sscasn_import_lock", _IMPORT_LOCK)


def _import_local_module(
    mod_name: str,
    expected_version: str | None = None,
    required_attr: str | None = None,
) -> Any:
    """
    Memuat modul lokal di `src/` dengan proteksi penuh terhadap race condition
    `KeyError` pada `importlib._bootstrap._load_unlocked` saat Streamlit Cloud
    melakukan hot-reload (`LocalSourcesWatcher` menghapus `sys.modules` di thread lain).
    """
    with _IMPORT_LOCK:
        last_err: BaseException | None = None
        for attempt in range(4):
            try:
                mod = importlib.import_module(mod_name)
                needs_reload = (
                    (
                        expected_version is not None
                        and getattr(mod, "MODULE_SCHEMA_VERSION", None) != expected_version
                    )
                    or (required_attr is not None and not hasattr(mod, required_attr))
                )
                if needs_reload:
                    if mod_name in sys.modules:
                        mod = importlib.reload(sys.modules[mod_name])
                    else:
                        mod = importlib.import_module(mod_name)
                return mod
            except KeyError as exc:
                last_err = exc
                time.sleep(0.05 * (attempt + 1))
            except ImportError as exc:
                last_err = exc
                time.sleep(0.05 * (attempt + 1))

        # Fallback deterministik langsung dari file tanpa `sys.modules.pop()`
        mod_path = _THIS_DIR / f"{mod_name}.py"
        spec = importlib.util.spec_from_file_location(mod_name, mod_path)
        if spec is None or spec.loader is None:
            raise ImportError(
                f"Gagal memuat spesifikasi modul {mod_name} dari {mod_path}"
            ) from last_err
        mod = importlib.util.module_from_spec(spec)
        sys.modules[mod_name] = mod
        spec.loader.exec_module(mod)
        return mod


_TARGET_SCHEMA_VERSION = "2026.13"
_cfg_mod = _import_local_module("config", expected_version=_TARGET_SCHEMA_VERSION)
_exp_mod = _import_local_module("exporter", required_attr="to_excel_bytes")
_fch_mod = _import_local_module(
    "fetcher", required_attr="canonicalize_pendidikan_label"
)

ALL_EVENTS_ID = getattr(_cfg_mod, "ALL_EVENTS_ID", "__ALL__")
ALL_EVENTS_LABEL = getattr(_cfg_mod, "ALL_EVENTS_LABEL", "Semua Event Seleksi")
COMMON_PENDIDIKAN_PRESETS = _cfg_mod.COMMON_PENDIDIKAN_PRESETS
DEFAULT_REF_PENDIDIKAN_URL = _cfg_mod.DEFAULT_REF_PENDIDIKAN_URL
DEFAULT_SPF_URL = _cfg_mod.DEFAULT_SPF_URL
DISPLAY_COLUMNS = _cfg_mod.DISPLAY_COLUMNS
JENIS_FORMASI_OPTIONS = _cfg_mod.JENIS_FORMASI_OPTIONS
JENIS_PENGADAAN_OPTIONS = _cfg_mod.JENIS_PENGADAAN_OPTIONS
MAX_DELAY_SECONDS = _cfg_mod.MAX_DELAY_SECONDS
MIN_DELAY_SECONDS = _cfg_mod.MIN_DELAY_SECONDS
NATIONAL_TARGET_FORMATIONS = getattr(_cfg_mod, "NATIONAL_TARGET_FORMATIONS", 154_052)
STYLER_MAX_ROWS = getattr(_cfg_mod, "STYLER_MAX_ROWS", 15_000)

build_export_filename = _exp_mod.build_export_filename
to_csv_bytes = _exp_mod.to_csv_bytes
to_excel_bytes = _exp_mod.to_excel_bytes
to_json_bytes = _exp_mod.to_json_bytes

PaginationProgress = _fch_mod.PaginationProgress
SSCASNFetchError = _fch_mod.SSCASNFetchError
fetch_formations_paginated = _fch_mod.fetch_formations_paginated
get_available_events = _fch_mod.get_available_events
get_available_instansi_jabatan_options = _fch_mod.get_available_instansi_jabatan_options
get_available_pendidikan_options = _fch_mod.get_available_pendidikan_options
get_event_dataset_summary = _fch_mod.get_event_dataset_summary
search_pendidikan_references = _fch_mod.search_pendidikan_references

# ============================================================================
# 1. KONFIGURASI HALAMAN STREAMLIT (NFR-1: Wide Layout & Light/Dark Compatible)
# ============================================================================
st.set_page_config(
    page_title="SSCASN Interactive Formation Explorer",
    page_icon=":material/account_balance:",
    layout="wide",
    initial_sidebar_state="expanded",
)

# Padding kartu KPI & tombol tutup sidebar («) yang selalu menempel (sticky) saat di-scroll ke bawah
st.html(
    """
    <style>
    .st-key-explore_kpi_grid :has(> [data-testid="stGridCell"]),
    .st-key-saved_kpi_grid :has(> [data-testid="stGridCell"]) {
        grid-auto-rows: 1fr !important;
    }
    .st-key-explore_kpi_grid [data-testid="stGridCell"] {
        background-color: var(--secondary-background-color) !important;
        padding: 1.0rem 1.15rem 1.05rem 1.15rem !important;
    }
    .st-key-saved_kpi_grid [data-testid="stGridCell"] {
        background-color: var(--secondary-background-color) !important;
        padding: 0.75rem 0.95rem 0.8rem 0.95rem !important;
    }
    .st-key-explore_kpi_grid [data-testid="stGridCellContent"],
    .st-key-saved_kpi_grid [data-testid="stGridCellContent"] {
        justify-content: space-between !important;
        gap: 0.25rem !important;
    }
    .st-key-national_progress_card {
        background-color: var(--secondary-background-color) !important;
        padding: 0.85rem 1.05rem !important;
        border-radius: 0.8rem !important;
    }
    .st-key-main_nav_tabs [role="tablist"] {
        display: flex !important;
        width: 100% !important;
        gap: 0.65rem !important;
        overflow: visible !important;
        background-color: var(--secondary-background-color) !important;
        border: 1.5px solid rgba(148, 163, 184, 0.42) !important;
        border-radius: 0.85rem !important;
        padding: 0.6rem 0.75rem !important;
    }
    .st-key-main_nav_tabs [role="tablist"]::after,
    .st-key-main_nav_tabs .react-aria-SelectionIndicator {
        display: none !important;
    }
    .st-key-main_nav_tabs [data-testid="stTab"] {
        flex: 1 1 50% !important;
        justify-content: center !important;
        min-height: 3.4rem !important;
        height: auto !important;
        padding: 0.75rem 1.15rem !important;
        border-radius: 0.75rem !important;
        transition: all 0.18s ease !important;
        white-space: normal !important;
        text-align: center !important;
        color: #ffffff !important;
    }
    .st-key-main_nav_tabs [data-testid="stTab"] p,
    .st-key-main_nav_tabs [data-testid="stTab"] span {
        color: #ffffff !important;
    }
    .st-key-main_nav_tabs [data-testid="stTab"] p {
        font-size: 1.04rem !important;
        font-weight: 700 !important;
        letter-spacing: 0.01em !important;
    }
    .st-key-main_nav_tabs [data-testid="stTab"]:nth-child(1) {
        background: linear-gradient(135deg, #25736d 0%, #2d8a83 100%) !important;
        border: 1.5px solid rgba(20, 184, 166, 0.45) !important;
        opacity: 0.88 !important;
    }
    .st-key-main_nav_tabs [data-testid="stTab"]:nth-child(1):hover {
        opacity: 0.96 !important;
        filter: brightness(1.04) !important;
    }
    .st-key-main_nav_tabs [data-testid="stTab"]:nth-child(1)[aria-selected="true"] {
        background: linear-gradient(135deg, #0d9488 0%, #14b8a6 100%) !important;
        border: 2px solid #2dd4bf !important;
        opacity: 1 !important;
        box-shadow: 0 4px 14px rgba(13, 148, 136, 0.36), inset 0 0 0 1px rgba(255, 255, 255, 0.35) !important;
    }
    .st-key-main_nav_tabs [data-testid="stTab"]:nth-child(2) {
        background: linear-gradient(135deg, #7c3aed 0%, #be185d 100%) !important;
        border: 1.5px solid rgba(236, 72, 153, 0.45) !important;
        opacity: 0.88 !important;
    }
    .st-key-main_nav_tabs [data-testid="stTab"]:nth-child(2):hover {
        opacity: 0.96 !important;
        filter: brightness(1.04) !important;
    }
    .st-key-main_nav_tabs [data-testid="stTab"]:nth-child(2)[aria-selected="true"] {
        background: linear-gradient(135deg, #9333ea 0%, #db2777 100%) !important;
        border: 2px solid #f472b6 !important;
        opacity: 1 !important;
        box-shadow: 0 4px 14px rgba(219, 39, 119, 0.38), inset 0 0 0 1px rgba(255, 255, 255, 0.35) !important;
    }
    .st-key-btn_sidebar_open_saved button {
        background: linear-gradient(135deg, #9333ea 0%, #db2777 100%) !important;
        border: 1.5px solid #f472b6 !important;
        color: #ffffff !important;
        min-height: 2.85rem !important;
        font-weight: 700 !important;
        box-shadow: 0 3px 12px rgba(219, 39, 119, 0.32) !important;
    }
    .st-key-btn_sidebar_open_saved button p,
    .st-key-btn_sidebar_open_saved button span {
        color: #ffffff !important;
    }
    .st-key-btn_sidebar_open_saved button:hover {
        filter: brightness(1.08) !important;
    }
    .st-key-presets_ls_bridge {
        display: none !important;
        margin: 0 !important;
        padding: 0 !important;
    }
    [class*="st-key-quick_preset_row_"] {
        flex-wrap: nowrap !important;
        align-items: center !important;
        width: 100% !important;
    }
    [class*="st-key-btn_quick_sidebar_"] {
        flex: 1 1 0% !important;
        min-width: 0 !important;
    }
    [class*="st-key-btn_del_quick_sidebar_"] {
        flex: 0 0 auto !important;
        width: auto !important;
    }
    [class*="st-key-btn_del_quick_sidebar_"] button {
        width: 2.15rem !important;
        min-width: 2.15rem !important;
        max-width: 2.15rem !important;
        height: 2.15rem !important;
        min-height: 2.15rem !important;
        padding: 0 !important;
        border-radius: 0.45rem !important;
    }
    @media (max-width: 640px) {
        .st-key-national_progress_card {
            padding: 0.65rem 0.78rem !important;
        }
        .st-key-explore_kpi_grid [data-testid="stGridCell"] {
            padding: 0.75rem 0.85rem 0.8rem 0.85rem !important;
        }
        .st-key-saved_kpi_grid [data-testid="stGridCell"] {
            padding: 0.55rem 0.7rem 0.6rem 0.7rem !important;
        }
        .st-key-saved_kpi_grid [data-testid="stMetricValue"] {
            font-size: 1.45rem !important;
        }
        .st-key-main_nav_tabs [role="tablist"] {
            padding: 0.5rem 0.6rem !important;
            gap: 0.45rem !important;
        }
        .st-key-main_nav_tabs [data-testid="stTab"] {
            min-height: 3.0rem !important;
            padding: 0.6rem 0.65rem !important;
        }
        .st-key-main_nav_tabs [data-testid="stTab"] p {
            font-size: 0.92rem !important;
        }
    }
    div[data-testid="stSidebarHeader"] {
        position: sticky !important;
        top: 0.45rem !important;
        z-index: 999 !important;
        background: transparent !important;
        pointer-events: none;
    }
    div[data-testid="stSidebarCollapseButton"] {
        visibility: visible !important;
        opacity: 1 !important;
        pointer-events: auto;
    }
    div[data-testid="stSidebarCollapseButton"] button {
        background-color: var(--secondary-background-color) !important;
        border: 1px solid rgba(148, 163, 184, 0.35) !important;
        border-radius: 0.5rem !important;
        box-shadow: 0 2px 8px rgba(0, 0, 0, 0.22) !important;
    }
    div[data-testid="stSidebar"] hr {
        margin-top: 0.35rem !important;
        margin-bottom: 0.45rem !important;
    }
    [data-testid="stStatusWidget"] {
        background-color: rgba(29, 78, 216, 0.16) !important;
        border: 1px solid rgba(59, 130, 246, 0.55) !important;
        border-radius: 999px !important;
        padding: 0.2rem 0.75rem !important;
        box-shadow: 0 2px 10px rgba(37, 99, 235, 0.25) !important;
    }
    div[data-testid="stExpander"] ol {
        padding-left: 2.35rem !important;
    }
    /* Kunci TOTAL seluruh interaksi (filter, atur kolom, expander, checkbox, popover)
       sejak milidetik ke-0 rerun berjalan ([data-stale="true"] atau [data-testid="stStatusWidget"]) */
    body:has([data-testid="stStatusWidget"]) section[data-testid="stMain"],
    body:has([data-testid="stStatusWidget"]) div[data-testid="stSidebarUserContent"],
    body:has([data-testid="stStatusWidget"]) div[data-testid="stPopoverBody"],
    body:has([data-testid="stStatusWidget"]) div[data-baseweb="popover"],
    body:has([data-stale="true"]) section[data-testid="stMain"],
    body:has([data-stale="true"]) div[data-testid="stSidebarUserContent"],
    body:has([data-stale="true"]) div[data-testid="stPopoverBody"],
    body:has([data-stale="true"]) div[data-baseweb="popover"] {
        pointer-events: none !important;
        cursor: progress !important;
        user-select: none !important;
        opacity: 0.65 !important;
    }
    body:has([data-testid="stStatusWidget"]) section[data-testid="stMain"] *,
    body:has([data-testid="stStatusWidget"]) div[data-testid="stSidebarUserContent"] *,
    body:has([data-testid="stStatusWidget"]) div[data-testid="stPopoverBody"] *,
    body:has([data-testid="stStatusWidget"]) div[data-baseweb="popover"] *,
    body:has([data-stale="true"]) section[data-testid="stMain"] *,
    body:has([data-stale="true"]) div[data-testid="stSidebarUserContent"] *,
    body:has([data-stale="true"]) div[data-testid="stPopoverBody"] *,
    body:has([data-stale="true"]) div[data-baseweb="popover"] * {
        pointer-events: none !important;
        cursor: progress !important;
        user-select: none !important;
    }
    </style>
    """
)

# Kolom utama yang ditampilkan secara default agar tabel ringan & bebas horizontal scroll berlebihan
# (Persyaratan Administrasi tetap tersedia di menu "Atur kolom", panel detail kartu, & seluruh hasil ekspor)
DEFAULT_VISIBLE_TABLE_COLUMNS: List[str] = [
    "Instansi",
    "Jabatan",
    "Unit Penempatan",
    "Kualifikasi Pendidikan",
    "Jenis Formasi",
    "Kuota Formasi",
    "Gaji Minimum (Rp)",
    "Gaji Maksimum (Rp)",
]


MAX_QUICK_PRESETS: int = 3

_PRESETS_LS_COMPONENT = getattr(sys, "_sscasn_presets_ls_comp_v1", None)
if _PRESETS_LS_COMPONENT is None:
    _PRESETS_LS_COMPONENT = st.components.v2.component(
        "sscasn_quick_presets_storage_v1",
        css="""
        :host {
            display: none !important;
            height: 0 !important;
        }
        """,
        js="""
        export default function(component) {
            const { data, setStateValue } = component;
            const STORAGE_KEY = "sscasn_user_quick_presets_v1";
            try {
                const mode = data?.mode || "read";
                const nonce = data?.nonce || "";
                if (mode === "write" && typeof data?.payload === "string") {
                    window.localStorage.setItem(STORAGE_KEY, data.payload);
                    window.__sscasnSyncedNonce = nonce;
                    return;
                }
                if (nonce && window.__sscasnSyncedNonce !== nonce) {
                    window.__sscasnSyncedNonce = nonce;
                    const stored = window.localStorage.getItem(STORAGE_KEY);
                    if (stored && stored !== "[]") {
                        setStateValue("raw_json", stored);
                    }
                }
            } catch (err) {
                if (data?.nonce) {
                    window.__sscasnSyncedNonce = data.nonce;
                }
            }
        }
        """,
    )
    setattr(sys, "_sscasn_presets_ls_comp_v1", _PRESETS_LS_COMPONENT)


# ============================================================================
# 2. INISIALISASI SESSION STATE & FORMATTER ANGKA INDONESIA
# ============================================================================
def init_session_state() -> None:
    """Inisialisasi variabel st.session_state & baca parameter URL bookmark bila tersedia."""
    defaults: Dict[str, Any] = {
        "df_formations": None,
        "search_meta": {},
        "pendidikan_candidates": [],
        "saved_formations": {},
        "user_quick_presets": [],
        "nav_main_menu": "explore",
        "table_version": 0,
        "_presets_hydrated": False,
        "_presets_dirty_write": False,
        "_presets_session_nonce": uuid.uuid4().hex,
        "_pending_preset_toast": "",
        "_collapse_sidebar_seq": 0,
        "_last_collapsed_seq": 0,
        "_tab_jump_seq": 0,
        "_last_tab_jump_seq": 0,
        "_qp_applied": False,
        "_auto_trigger_search": False,
    }
    for key, val in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = val

    # Terapkan parameter URL bookmark (?pend=...&pengadaan=...&formasi=...&auto=1) saat sesi baru / F5
    if not st.session_state["_qp_applied"]:
        st.session_state["_qp_applied"] = True
        qp = st.query_params
        qp_pend = str(qp.get("pend", "")).strip()
        qp_pengadaan = str(qp.get("pengadaan", "")).strip()
        qp_formasi = str(qp.get("formasi", "")).strip()
        qp_instansi = str(qp.get("instansi", "")).strip()
        qp_jabatan = str(qp.get("jabatan", "")).strip()
        qp_event = str(qp.get("event", "")).strip()
        qp_auto = str(qp.get("auto", "")).strip() == "1"

        if qp_event:
            st.session_state["select_event_id"] = qp_event
        if qp_pend:
            st.session_state["select_pendidikan_v3"] = qp_pend
        if qp_pengadaan in JENIS_PENGADAAN_OPTIONS:
            st.session_state["select_jenis_pengadaan"] = qp_pengadaan
        if qp_formasi in JENIS_FORMASI_OPTIONS:
            st.session_state["select_jenis_formasi"] = qp_formasi
        if qp_instansi:
            st.session_state["input_instansi"] = qp_instansi
        if qp_jabatan:
            st.session_state["input_jabatan"] = qp_jabatan
        if qp_auto:
            st.session_state["_auto_trigger_search"] = True


def _build_quick_preset_dict(
    pend: str,
    pengadaan: str,
    formasi: str,
    instansi: str,
    jabatan: str,
    event_id: str = "",
    event_name: str = "",
) -> Dict[str, str]:
    """Menyusun struktur dict dan label rapi untuk 1 item Pintasan 1-Klik pribadi."""
    pend_c = pend.strip()
    inst_c = instansi.strip()
    jab_c = jabatan.strip()
    ev_id_c = event_id.strip()
    ev_name_c = event_name.strip()
    pend_display = pend_c if pend_c else "Semua Jurusan"
    parts = [pend_display, pengadaan, formasi]
    if inst_c:
        parts.append(inst_c)
    if jab_c:
        parts.append(jab_c)
    if ev_id_c and ev_name_c and "nasional" not in ev_name_c.lower() and not ev_id_c.startswith("demo"):
        parts.append(ev_name_c)
    label = " • ".join(parts)
    preset_id = "|".join(
        [pend_c.upper(), pengadaan, formasi, inst_c.upper(), jab_c.upper(), ev_id_c]
    )
    return {
        "id": preset_id,
        "label": label,
        "pend": pend_c,
        "pengadaan": pengadaan,
        "formasi": formasi,
        "instansi": inst_c,
        "jabatan": jab_c,
        "event_id": ev_id_c,
        "event_name": ev_name_c,
    }


def _parse_presets_json(raw_json: Any) -> List[Dict[str, str]]:
    """Mem-parsing JSON Pintasan 1-Klik dari localStorage secara aman dan tervalidasi (maks 3)."""
    if not raw_json:
        return []
    try:
        parsed = json.loads(raw_json) if isinstance(raw_json, str) else raw_json
    except (TypeError, ValueError, json.JSONDecodeError):
        return []
    if not isinstance(parsed, list):
        return []

    seen_ids: set[str] = set()
    cleaned: List[Dict[str, str]] = []
    for item in parsed:
        if not isinstance(item, dict):
            continue
        pend = str(item.get("pend", "") or "").strip()
        pengadaan = str(item.get("pengadaan", "Semua Pengadaan") or "Semua Pengadaan").strip()
        if pengadaan not in JENIS_PENGADAAN_OPTIONS:
            pengadaan = "Semua Pengadaan"
        formasi = str(item.get("formasi", "Semua Jenis Formasi") or "Semua Jenis Formasi").strip()
        if formasi not in JENIS_FORMASI_OPTIONS:
            formasi = "Semua Jenis Formasi"
        instansi = str(item.get("instansi", "") or "").strip()
        jabatan = str(item.get("jabatan", "") or "").strip()
        event_id = str(item.get("event_id", "") or "").strip()
        event_name = str(item.get("event_name", "") or "").strip()
        entry = _build_quick_preset_dict(
            pend, pengadaan, formasi, instansi, jabatan, event_id=event_id, event_name=event_name
        )
        if entry["id"] not in seen_ids:
            seen_ids.add(entry["id"])
            cleaned.append(entry)
        if len(cleaned) >= MAX_QUICK_PRESETS:
            break
    return cleaned


def _on_presets_ls_change() -> None:
    """Callback sinkronisasi awal Pintasan 1-Klik dari localStorage browser ke session_state."""
    if st.session_state.get("_presets_hydrated", False):
        return
    comp_val = st.session_state.get("presets_ls_bridge")
    raw = (
        comp_val.get("raw_json")
        if isinstance(comp_val, dict)
        else getattr(comp_val, "raw_json", "[]")
    )
    parsed = _parse_presets_json(raw)
    st.session_state["user_quick_presets"] = parsed
    st.session_state["_presets_hydrated"] = True
    st.session_state["chk_save_quick_preset"] = len(parsed) < MAX_QUICK_PRESETS


def _apply_quick_preset(preset: Dict[str, str]) -> None:
    """Callback 1-klik: mengisi seluruh filter pribadi dan langsung memicu pencarian."""
    if preset.get("event_id"):
        st.session_state["select_event_id"] = preset["event_id"]
    st.session_state["select_pendidikan_v3"] = preset.get("pend") or None
    st.session_state["select_jenis_pengadaan"] = (
        preset.get("pengadaan") or "Semua Pengadaan"
    )
    st.session_state["select_jenis_formasi"] = (
        preset.get("formasi") or "Semua Jenis Formasi"
    )
    st.session_state["input_instansi"] = preset.get("instansi") or None
    st.session_state["input_jabatan"] = preset.get("jabatan") or None
    st.session_state["chk_save_quick_preset"] = (
        len(st.session_state.get("user_quick_presets", [])) < MAX_QUICK_PRESETS
    )
    st.session_state["_auto_trigger_search"] = True


def _delete_quick_preset(idx: int) -> None:
    """Menghapus 1 Pintasan 1-Klik pribadi dan menandai penulisan ulang ke localStorage."""
    presets = list(st.session_state.get("user_quick_presets", []))
    if 0 <= idx < len(presets):
        presets.pop(idx)
        st.session_state["user_quick_presets"] = presets
        st.session_state["_presets_hydrated"] = True
        st.session_state["_presets_dirty_write"] = True
        st.session_state["chk_save_quick_preset"] = len(presets) < MAX_QUICK_PRESETS
        st.session_state["_pending_preset_toast"] = "Pintasan 1-Klik dihapus dari browser Anda."


def _on_search_submit_click() -> None:
    """Menyimpan filter aktif sebagai Pintasan 1-Klik bila checkbox dicentang saat klik Cari."""
    if not st.session_state.get("chk_save_quick_preset", False):
        return

    pend = str(st.session_state.get("select_pendidikan_v3") or "").strip()
    pengadaan = str(
        st.session_state.get("select_jenis_pengadaan") or "Semua Pengadaan"
    )
    formasi = str(
        st.session_state.get("select_jenis_formasi") or "Semua Jenis Formasi"
    )
    instansi = str(st.session_state.get("input_instansi") or "").strip()
    jabatan = str(st.session_state.get("input_jabatan") or "").strip()
    ev_id = str(st.session_state.get("select_event_id") or "").strip()
    ev_name = str(st.session_state.get("_active_event_name") or "").strip()

    entry = _build_quick_preset_dict(
        pend, pengadaan, formasi, instansi, jabatan, event_id=ev_id, event_name=ev_name
    )
    presets = list(st.session_state.get("user_quick_presets", []))
    if any(p.get("id") == entry["id"] for p in presets):
        st.session_state["chk_save_quick_preset"] = len(presets) < MAX_QUICK_PRESETS
        return
    if len(presets) >= MAX_QUICK_PRESETS:
        st.session_state["chk_save_quick_preset"] = False
        return

    presets.append(entry)
    st.session_state["user_quick_presets"] = presets
    st.session_state["_presets_hydrated"] = True
    st.session_state["_presets_dirty_write"] = True
    st.session_state["chk_save_quick_preset"] = len(presets) < MAX_QUICK_PRESETS
    st.session_state["_pending_preset_toast"] = (
        f"Disimpan ke Pintasan 1-Klik ({len(presets)}/{MAX_QUICK_PRESETS})!"
    )


def _request_tab_jump(target: str, collapse_mobile_sidebar: bool = False) -> None:
    """Meminta perpindahan tab secara terprogram (misal dari tombol pintasan atau pencarian baru)."""
    st.session_state["nav_main_menu"] = target
    st.session_state["_tab_jump_seq"] = int(st.session_state.get("_tab_jump_seq", 0)) + 1
    if collapse_mobile_sidebar:
        st.session_state["_collapse_sidebar_seq"] = int(st.session_state.get("_collapse_sidebar_seq", 0)) + 1


def _open_saved_tab_callback() -> None:
    """Berpindah langsung ke tab Formasi Tersimpan dan menutup sidebar di layar mobile."""
    _request_tab_jump("saved", collapse_mobile_sidebar=True)


init_session_state()


def format_ribuan(value: Any) -> str:
    """Memformat angka bulat dengan pemisah ribuan titik ala Indonesia (contoh: 2.386)."""
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return "0"
    try:
        return f"{int(value):,}".replace(",", ".")
    except (ValueError, TypeError):
        return str(value)


def format_rupiah(value: Any) -> str:
    """Memformat nominal gaji ke Rupiah bertitik ribuan (contoh: Rp 2.785.700), atau '-' bila 0."""
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return "-"
    try:
        num = int(value)
    except (ValueError, TypeError):
        return "-"
    if num <= 0:
        return "-"
    return f"Rp {num:,}".replace(",", ".")


def style_formations_for_grid(df_view: pd.DataFrame) -> Styler | pd.DataFrame:
    """
    Menerapkan pemformatan tampilan titik ribuan Indonesia (`Rp 2.785.700` & `1.250`)
    pada sel tabel sambil tetap mempertahankan tipe numerik int64 untuk pengurutan kolom.
    """
    if df_view.empty:
        return df_view

    formatters: Dict[str, Callable[[Any], str]] = {}
    if "Gaji Minimum (Rp)" in df_view.columns:
        formatters["Gaji Minimum (Rp)"] = format_rupiah
    if "Gaji Maksimum (Rp)" in df_view.columns:
        formatters["Gaji Maksimum (Rp)"] = format_rupiah
    if "Kuota Formasi" in df_view.columns:
        formatters["Kuota Formasi"] = format_ribuan
    if "Pelamar MS" in df_view.columns:
        formatters["Pelamar MS"] = format_ribuan

    if not formatters:
        return df_view
    return df_view.style.format(formatters)


def _render_expander_close_footer(label: str = "Tutup Daftar Ini") -> None:
    """Tombol tutup expander di bagian bawah agar tidak perlu scroll ke atas lagi."""
    st.html(
        f"""
        <div style="display:flex;justify-content:flex-end;margin-top:0.5rem;">
            <button type="button" class="sscasn-close-exp-btn"
                style="background:var(--secondary-background-color);color:var(--text-color);border:1px solid rgba(148,163,184,0.4);border-radius:0.45rem;padding:0.35rem 0.85rem;font-size:0.82rem;font-weight:600;cursor:pointer;">
                ▲ {label}
            </button>
        </div>
        <script>
        if (!window.__sscasnExpanderCloseBound) {{
            window.__sscasnExpanderCloseBound = true;
            document.addEventListener('click', function (e) {{
                const btn = e.target && e.target.closest ? e.target.closest('.sscasn-close-exp-btn') : null;
                if (!btn) return;
                const det = btn.closest('details');
                if (det && det.open) {{
                    const sum = det.querySelector(':scope > summary');
                    if (sum) {{
                        sum.click();
                        sum.scrollIntoView({{behavior: 'smooth', block: 'nearest'}});
                    }}
                }}
            }});
        }}
        </script>
        """,
        unsafe_allow_javascript=True,
    )


def _formation_row_key(row: pd.Series | Dict[str, Any]) -> str:
    """Membuat kunci unik stabil untuk satu formasi agar dapat disimpan lintas pencarian."""
    kode = str(row.get("Kode Formasi", "") or "").strip()
    if kode and kode != "-":
        return f"kode::{kode}"
    parts = [
        str(row.get("Instansi", "") or "").strip(),
        str(row.get("Jabatan", "") or "").strip(),
        str(row.get("Unit Penempatan", "") or "").strip(),
        str(row.get("Jenis Formasi", "") or "").strip(),
    ]
    return "meta::" + "|".join(parts)


def _row_to_saved_dict(row: pd.Series | Dict[str, Any]) -> Dict[str, Any]:
    """Mengonversi baris DataFrame/Series menjadi dict Python murni yang aman diserialisasi ke JSON."""
    raw = row.to_dict() if isinstance(row, pd.Series) else dict(row)
    cleaned: Dict[str, Any] = {}
    for k, v in raw.items():
        if hasattr(v, "item"):
            v = v.item()
        elif isinstance(v, float) and math.isnan(v):
            v = None
        cleaned[str(k)] = v
    return cleaned


def _toggle_saved_formation(row_dict: Dict[str, Any]) -> bool:
    """Menambah atau menghapus satu formasi dari daftar tersimpan. Mengembalikan True bila tersimpan."""
    saved: Dict[str, Dict[str, Any]] = st.session_state.setdefault("saved_formations", {})
    rkey = _formation_row_key(row_dict)
    if rkey in saved:
        del saved[rkey]
        return False
    saved[rkey] = row_dict
    return True


def _save_dataframe_rows(df_rows: pd.DataFrame) -> int:
    """Menyimpan seluruh baris pada DataFrame ke daftar tersimpan; mengembalikan jumlah baru ditambahkan."""
    if df_rows.empty:
        return 0
    saved: Dict[str, Dict[str, Any]] = st.session_state.setdefault("saved_formations", {})
    added = 0
    for _, r in df_rows.iterrows():
        rkey = _formation_row_key(r)
        if rkey not in saved:
            saved[rkey] = _row_to_saved_dict(r)
            added += 1
    return added


def render_formation_detail_card(
    row: pd.Series,
    item_number: int | None = None,
    show_save_button: bool = True,
    key_prefix: str = "detail",
) -> None:
    """
    Merender kartu detail lengkap satu formasi (Deskripsi Pekerjaan & daftar bernomor
    Persyaratan Administrasi lengkap dengan badge WAJIB seperti portal SSCASN).
    """
    prefix = f"{item_number}. " if item_number is not None else ""
    gaji_str = (
        f"{format_rupiah(row.get('Gaji Minimum (Rp)', 0))} – {format_rupiah(row.get('Gaji Maksimum (Rp)', 0))}"
        if int(row.get("Gaji Maksimum (Rp)", 0) or 0) > 0
        else "Belum dicantumkan instansi"
    )
    with st.container(border=True):
        st.markdown(
            f"#### {prefix}{row.get('Jabatan', '-')}  \n"
            f"**{row.get('Instansi', '-')}** &nbsp; :blue-badge[{row.get('Jenis Pengadaan', '-')}] "
            f":violet-badge[{row.get('Jenis Formasi', '-')}]"
        )
        st.caption(
            f":material/location_on: **Penempatan:** {row.get('Unit Penempatan', '-')}  \n"
            f":material/groups: **Kuota:** {format_ribuan(row.get('Kuota Formasi', 0))} orang  \n"
            f":material/payments: **Estimasi Gaji:** {gaji_str}  \n"
            f":material/schedule: **Usia:** {row.get('Rentang Usia', '-')}"
        )
        raw_pend = str(row.get("Kualifikasi Pendidikan", "-")).strip()
        pend_items = [p.strip() for p in re.split(r"\s*[|/]\s*", raw_pend) if p.strip()]
        if len(pend_items) > 3 or len(raw_pend) > 120:
            preview_items = " • ".join(f"`{p}`" for p in pend_items[:3]) if len(pend_items) > 1 else f"`{raw_pend[:95]}...`"
            extra_count = max(len(pend_items) - 3, 0)
            extra_badge = f" &nbsp; :blue-badge[+{extra_count} jurusan lainnya]" if extra_count > 0 else ""
            st.markdown(f":material/school: **Kualifikasi Pendidikan:** {preview_items}{extra_badge}")
            with st.expander(
                f"Lihat Seluruh Kualifikasi Pendidikan ({len(pend_items)} Jurusan)",
                expanded=False,
            ):
                st.markdown("\n".join(f"{idx_p}. `{p}`" for idx_p, p in enumerate(pend_items, start=1)))
                _render_expander_close_footer("Tutup Daftar Jurusan")
        else:
            st.markdown(f":material/school: **Kualifikasi Pendidikan:** `{raw_pend}`")

        with st.container(horizontal=True):
            if show_save_button:
                row_key = _formation_row_key(row)
                saved_map: Dict[str, Dict[str, Any]] = st.session_state.get("saved_formations", {})
                is_saved = row_key in saved_map
                save_label = "Tersimpan (Hapus)" if is_saved else "Simpan Formasi"
                save_icon = ":material/bookmark_added:" if is_saved else ":material/bookmark_add:"
                save_btn_key = f"btn_save_{key_prefix}_{abs(hash(row_key)) % 10_000_000}_{item_number or 0}"
                if st.button(
                    save_label,
                    icon=save_icon,
                    type="primary" if not is_saved else "secondary",
                    key=save_btn_key,
                ):
                    now_saved = _toggle_saved_formation(_row_to_saved_dict(row))
                    st.toast(
                        "Tersimpan! Buka tab 'Formasi Tersimpan' di bagian atas halaman."
                        if now_saved
                        else "Formasi dihapus dari daftar tersimpan.",
                        icon=":material/bookmarks:",
                    )
                    st.session_state["nav_main_menu"] = (
                        "saved" if key_prefix == "saved_tab" else "explore"
                    )
                    st.rerun(scope="app")
                if is_saved and key_prefix != "saved_tab":
                    goto_btn_key = (
                        f"btn_goto_saved_{key_prefix}_{abs(hash(row_key)) % 10_000_000}_{item_number or 0}"
                    )
                    if st.button(
                        f"Buka Tab Tersimpan ({format_ribuan(len(saved_map))})",
                        icon=":material/bookmarks:",
                        type="primary",
                        key=goto_btn_key,
                    ):
                        _request_tab_jump("saved")
                        st.rerun(scope="app")
            st.link_button(
                "Buka Portal Formasi SSCASN",
                url="https://sscasn.bkn.go.id/daftar-formasi/",
                icon=":material/open_in_new:",
                type="primary",
            )
            st.link_button(
                "Daftar / Login SSCASN",
                url="https://daftar-sscasn.bkn.go.id/login",
                icon=":material/login:",
                type="primary",
            )

        desc_text = str(row.get("Deskripsi Pekerjaan", "-")).strip()
        st.markdown(":material/description: **DESKRIPSI PEKERJAAN**")
        if desc_text and desc_text != "-":
            st.markdown(desc_text)
        else:
            st.caption("Belum ada rincian deskripsi pekerjaan dari instansi.")

        raw_req = str(row.get("Persyaratan Administrasi", "-")).strip()
        req_lines = [ln.strip() for ln in raw_req.splitlines() if ln.strip()] if raw_req and raw_req != "-" else []

        st.markdown(
            f":material/checklist: **PERSYARATAN ADMINISTRASI** &nbsp; "
            f":blue-badge[{len(req_lines)} dokumen]"
        )
        if not req_lines:
            st.caption("Belum ada rincian persyaratan administrasi pada data formasi ini.")
        else:
            for idx_line, line in enumerate(req_lines, start=1):
                # Ekstrak nomor urut dan tag [WAJIB ...] bila tersedia
                m = re.match(r"^(\d+)\.\s*(?:\[([^\]]+)\]\s*)?(.*)$", line)
                if m:
                    num_str = m.group(1)
                    badge_tag = (m.group(2) or "").strip()
                    doc_body = m.group(3).strip()
                else:
                    num_str = str(idx_line)
                    badge_tag = ""
                    doc_body = line

                with st.container(border=True):
                    if badge_tag:
                        st.markdown(
                            f":blue-badge[{num_str}] &nbsp; {doc_body}  \n"
                            f":red-badge[:material/check_circle: {badge_tag}]"
                        )
                    else:
                        st.markdown(f":blue-badge[{num_str}] &nbsp; {doc_body}")


def _render_saved_comparison_section(df_saved: pd.DataFrame) -> None:
    """Merender perbandingan berdampingan (side-by-side) untuk 2 formasi yang sudah disimpan."""
    with st.container(border=True):
        st.markdown("**:material/compare_arrows: Bandingkan 2 Formasi Tersimpan (Side-by-Side)**")
        if len(df_saved) < 2:
            st.info(
                "Simpan minimal **2 formasi** (dari pencarian yang sama maupun berbeda) untuk membandingkan "
                "kuota, estimasi gaji, penempatan, cakupan jurusan, dan syarat dokumen secara berdampingan.",
                title="Simpan Minimal 2 Formasi untuk Membandingkan",
                icon=":material/compare_arrows:",
            )
            return

        # Jaga agar indeks pilihan tetap aman bila ada item tersimpan yang baru dihapus
        for state_key, fallback_idx in (("cmp_saved_idx_a", 0), ("cmp_saved_idx_b", min(1, len(df_saved) - 1))):
            cur_val = st.session_state.get(state_key)
            if cur_val is not None and (not isinstance(cur_val, int) or cur_val < 0 or cur_val >= len(df_saved)):
                st.session_state[state_key] = fallback_idx

        def _fmt_cmp_option(i: int) -> str:
            return (
                f"{i + 1}. {df_saved.iloc[i].get('Jabatan', '-')} — "
                f"{df_saved.iloc[i].get('Instansi', '-')} "
                f"({df_saved.iloc[i].get('Unit Penempatan', '-')})"
            )

        cmp_col1, cmp_col2 = st.columns(2)
        with cmp_col1:
            idx_a = st.selectbox(
                "Formasi A",
                options=list(range(len(df_saved))),
                index=0,
                format_func=_fmt_cmp_option,
                key="cmp_saved_idx_a",
            )
        with cmp_col2:
            idx_b = st.selectbox(
                "Formasi B",
                options=list(range(len(df_saved))),
                index=1,
                format_func=_fmt_cmp_option,
                key="cmp_saved_idx_b",
            )

        if idx_a is None or idx_b is None or idx_a == idx_b:
            st.warning(
                "Pilih dua formasi yang berbeda pada **Formasi A** dan **Formasi B** di atas.",
                title="Formasi Sama Dipilih",
                icon=":material/info:",
            )
            return

        row_a = df_saved.iloc[idx_a]
        row_b = df_saved.iloc[idx_b]

        def _safe_int(val: Any) -> int:
            try:
                if val is None or (isinstance(val, float) and math.isnan(val)):
                    return 0
                return int(float(val))
            except (ValueError, TypeError):
                return 0

        def _count_majors(row_item: pd.Series) -> int:
            raw_p = str(row_item.get("Kualifikasi Pendidikan", "-") or "-").strip()
            if not raw_p or raw_p == "-":
                return 0
            return len([p for p in re.split(r"\s*[|/]\s*", raw_p) if p.strip() and p.strip() != "-"])

        def _count_docs(row_item: pd.Series) -> int:
            raw_r = str(row_item.get("Persyaratan Administrasi", "-") or "-").strip()
            if not raw_r or raw_r == "-":
                return 0
            return len([ln for ln in raw_r.splitlines() if ln.strip() and ln.strip() != "-"])

        kuota_a, kuota_b = _safe_int(row_a.get("Kuota Formasi")), _safe_int(row_b.get("Kuota Formasi"))
        gmin_a, gmax_a = _safe_int(row_a.get("Gaji Minimum (Rp)")), _safe_int(row_a.get("Gaji Maksimum (Rp)"))
        gmin_b, gmax_b = _safe_int(row_b.get("Gaji Minimum (Rp)")), _safe_int(row_b.get("Gaji Maksimum (Rp)"))
        pend_a_cnt, pend_b_cnt = _count_majors(row_a), _count_majors(row_b)
        req_a_cnt, req_b_cnt = _count_docs(row_a), _count_docs(row_b)

        badges: List[str] = []
        if kuota_a > kuota_b:
            badges.append(f":green-badge[:material/groups: Kuota A lebih banyak (+{format_ribuan(kuota_a - kuota_b)})]")
        elif kuota_b > kuota_a:
            badges.append(f":green-badge[:material/groups: Kuota B lebih banyak (+{format_ribuan(kuota_b - kuota_a)})]")
        else:
            badges.append(f":gray-badge[:material/groups: Kuota sama ({format_ribuan(kuota_a)} orang)]")

        if gmax_a > 0 and gmax_b > 0:
            if gmax_a > gmax_b:
                badges.append(f":blue-badge[:material/payments: Gaji maks A lebih tinggi (+{format_rupiah(gmax_a - gmax_b)})]")
            elif gmax_b > gmax_a:
                badges.append(f":blue-badge[:material/payments: Gaji maks B lebih tinggi (+{format_rupiah(gmax_b - gmax_a)})]")
            else:
                badges.append(f":gray-badge[:material/payments: Gaji maks sama ({format_rupiah(gmax_a)})]")

        badges.append(
            f":violet-badge[:material/checklist: Dokumen syarat: A {req_a_cnt} vs B {req_b_cnt}]"
        )
        st.markdown(" &nbsp; ".join(badges))

        gaji_text_a = f"{format_rupiah(gmin_a)} – {format_rupiah(gmax_a)}" if gmax_a > 0 else "Belum dicantumkan instansi"
        gaji_text_b = f"{format_rupiah(gmin_b)} – {format_rupiah(gmax_b)}" if gmax_b > 0 else "Belum dicantumkan instansi"

        df_cmp = pd.DataFrame(
            [
                ("Jabatan", str(row_a.get("Jabatan", "-")), str(row_b.get("Jabatan", "-"))),
                ("Instansi", str(row_a.get("Instansi", "-")), str(row_b.get("Instansi", "-"))),
                ("Unit Penempatan", str(row_a.get("Unit Penempatan", "-")), str(row_b.get("Unit Penempatan", "-"))),
                (
                    "Pengadaan & Jenis Formasi",
                    f"{row_a.get('Jenis Pengadaan', '-')} • {row_a.get('Jenis Formasi', '-')}",
                    f"{row_b.get('Jenis Pengadaan', '-')} • {row_b.get('Jenis Formasi', '-')}",
                ),
                ("Kuota Kebutuhan", f"{format_ribuan(kuota_a)} orang", f"{format_ribuan(kuota_b)} orang"),
                ("Estimasi Gaji", gaji_text_a, gaji_text_b),
                ("Rentang Usia", str(row_a.get("Rentang Usia", "-")), str(row_b.get("Rentang Usia", "-"))),
                ("Ramah Disabilitas", str(row_a.get("Ramah Disabilitas", "-")), str(row_b.get("Ramah Disabilitas", "-"))),
                ("Cakupan Jurusan Diterima", f"{pend_a_cnt} jurusan", f"{pend_b_cnt} jurusan"),
                ("Jumlah Dokumen Persyaratan", f"{req_a_cnt} dokumen", f"{req_b_cnt} dokumen"),
            ],
            columns=["Aspek Perbandingan", "Formasi A", "Formasi B"],
        )
        st.dataframe(
            df_cmp,
            hide_index=True,
            width="stretch",
            alt="Tabel perbandingan berdampingan Formasi A dan Formasi B",
        )

        with st.expander(
            ":material/splitscreen: Lihat Rincian Deskripsi & Dokumen Persyaratan Berdampingan (A vs B)",
            expanded=False,
        ):
            col_det_a, col_det_b = st.columns(2)
            with col_det_a:
                st.markdown("##### :blue-badge[Formasi A]")
                render_formation_detail_card(row_a, show_save_button=False, key_prefix="cmp_card_a")
            with col_det_b:
                st.markdown("##### :violet-badge[Formasi B]")
                render_formation_detail_card(row_b, show_save_button=False, key_prefix="cmp_card_b")
            _render_expander_close_footer("Tutup Perbandingan Rincian")


def _render_saved_formations_panel() -> None:
    """Merender menu khusus 'Formasi Tersimpan' agar formasi lintas pencarian mudah dilihat dalam satu tempat."""
    saved_map: Dict[str, Dict[str, Any]] = st.session_state.get("saved_formations", {})
    st.subheader(":material/bookmarks: Formasi Tersimpan")
    st.caption(
        "Semua formasi yang Anda simpan dari berbagai pencarian berkumpul di sini. "
        "Anda dapat membandingkan detail, menghapus item, atau mengunduh sekaligus."
    )

    if not saved_map:
        st.info(
            "Belum ada formasi yang disimpan.\n\n"
            "Cara menyimpan: buka **Detail Formasi** lalu klik **Simpan Formasi**, atau centang baris "
            "pada tabel hasil pencarian lalu klik **Simpan Formasi Tercentang**.",
            title="Daftar Formasi Tersimpan Masih Kosong",
            icon=":material/bookmark_border:",
        )
    else:
        saved_keys = list(saved_map.keys())
        df_saved = pd.DataFrame([saved_map[k] for k in saved_keys])
        quota_series = (
            pd.to_numeric(df_saved["Kuota Formasi"], errors="coerce").fillna(0)
            if "Kuota Formasi" in df_saved.columns and not df_saved.empty
            else pd.Series(dtype="float64")
        )
        total_saved_quota = int(quota_series.sum()) if not quota_series.empty else 0
        max_saved_quota = int(quota_series.max()) if not quota_series.empty else 0
        total_saved_inst = (
            int(df_saved["Instansi"].nunique()) if "Instansi" in df_saved.columns else 0
        )

        saved_kpi_grid = st.grid(
            4, min_column_width=145, gap="small", border=True, key="saved_kpi_grid"
        )
        with saved_kpi_grid.cell():
            st.metric(
                label="Total Formasi",
                value=format_ribuan(len(df_saved)),
                icon=":material/bookmarks:",
            )
        with saved_kpi_grid.cell():
            st.metric(
                label="Total Kuota",
                value=format_ribuan(total_saved_quota),
                icon=":material/groups:",
            )
        with saved_kpi_grid.cell():
            st.metric(
                label="Total Instansi",
                value=format_ribuan(total_saved_inst),
                icon=":material/account_balance:",
            )
        with saved_kpi_grid.cell():
            st.metric(
                label="Kuota Terbanyak",
                value=format_ribuan(max_saved_quota),
                icon=":material/trending_up:",
            )

        preview_cols = [
            c
            for c in (
                "Instansi",
                "Jabatan",
                "Unit Penempatan",
                "Kualifikasi Pendidikan",
                "Jenis Pengadaan",
                "Jenis Formasi",
                "Kuota Formasi",
                "Gaji Minimum (Rp)",
                "Gaji Maksimum (Rp)",
            )
            if c in df_saved.columns
        ]
        st.dataframe(
            df_saved[preview_cols]
            if len(df_saved) > STYLER_MAX_ROWS
            else style_formations_for_grid(df_saved[preview_cols]),
            hide_index=True,
            width="stretch",
            alt="Tabel daftar formasi tersimpan lintas pencarian",
        )

        with st.container(horizontal=True):
            if st.button(
                "Kosongkan Semua Tersimpan",
                icon=":material/delete_sweep:",
                type="secondary",
                key="btn_clear_all_saved",
            ):
                st.session_state["saved_formations"] = {}
                _request_tab_jump("saved")
                st.toast("Seluruh formasi tersimpan dikosongkan.", icon=":material/delete:")
                st.rerun()

        _render_saved_comparison_section(df_saved)

        st.markdown("**:material/fact_check: Lihat Detail / Hapus Formasi Tersimpan**")
        chosen_saved_idx = st.selectbox(
            "Pilih Formasi Tersimpan",
            options=list(range(len(df_saved))),
            format_func=lambda i: (
                f"{i + 1}. {df_saved.iloc[i].get('Jabatan', '-')} — "
                f"{df_saved.iloc[i].get('Instansi', '-')} "
                f"({df_saved.iloc[i].get('Unit Penempatan', '-')})"
            ),
            key="select_saved_detail_idx",
        )
        if chosen_saved_idx is not None and 0 <= chosen_saved_idx < len(df_saved):
            render_formation_detail_card(
                df_saved.iloc[chosen_saved_idx],
                show_save_button=True,
                key_prefix="saved_tab",
            )

        st.divider()
        st.markdown("**:material/download: Unduh Seluruh Formasi Tersimpan**")
        saved_meta = {
            "resolved_pendidikan": "FORMASI_TERSIMPAN",
            "total_records": len(df_saved),
        }
        dl1, dl2, dl3 = st.columns(3)
        with dl1:
            st.download_button(
                label=f"CSV ({format_ribuan(len(df_saved))})",
                icon=":material/csv:",
                data=lambda: to_csv_bytes(df_saved),
                file_name=build_export_filename("formasi_tersimpan", "csv", "saved", len(df_saved)),
                mime="text/csv",
                on_click="ignore",
                width="stretch",
                type="primary",
                key="dl_saved_csv",
            )
        with dl2:
            st.download_button(
                label=f"Excel ({format_ribuan(len(df_saved))})",
                icon=":material/table:",
                data=lambda: to_excel_bytes(df_saved, sheet_name="Formasi Tersimpan", metadata=saved_meta),
                file_name=build_export_filename("formasi_tersimpan", "xlsx", "saved", len(df_saved)),
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                on_click="ignore",
                width="stretch",
                type="primary",
                key="dl_saved_xlsx",
            )
        with dl3:
            st.download_button(
                label=f"JSON ({format_ribuan(len(df_saved))})",
                icon=":material/data_object:",
                data=lambda: to_json_bytes(df_saved, include_metadata=saved_meta),
                file_name=build_export_filename("formasi_tersimpan", "json", "saved", len(df_saved)),
                mime="application/json",
                on_click="ignore",
                width="stretch",
                type="primary",
                key="dl_saved_json",
            )

    with st.expander(":material/sync_saved_locally: Cadangkan / Pulihkan Daftar Tersimpan (JSON)", expanded=False):
        st.caption(
            "Unduh file cadangan `.json` agar daftar formasi tersimpan Anda tidak hilang saat tab browser ditutup atau di-refresh."
        )
        if saved_map:
            backup_bytes = json.dumps(list(saved_map.values()), ensure_ascii=False, indent=2).encode("utf-8")
            st.download_button(
                label="Unduh Cadangan Daftar (.json)",
                icon=":material/download:",
                data=backup_bytes,
                file_name="cadangan_formasi_tersimpan.json",
                mime="application/json",
                key="dl_saved_backup_json",
            )
        uploaded_backup = st.file_uploader(
            "Pulihkan dari File Cadangan (.json)",
            type=["json"],
            key="upload_saved_backup_json",
        )
        if uploaded_backup is not None:
            try:
                loaded_items = json.loads(uploaded_backup.getvalue().decode("utf-8"))
                if isinstance(loaded_items, dict) and isinstance(loaded_items.get("data"), list):
                    loaded_items = loaded_items["data"]
                if isinstance(loaded_items, list):
                    restored_count = _save_dataframe_rows(pd.DataFrame(loaded_items))
                    if restored_count > 0:
                        st.toast(f"{restored_count} formasi berhasil dipulihkan!", icon=":material/check_circle:")
                        st.rerun()
                    else:
                        st.info("Seluruh formasi dalam file cadangan sudah ada di daftar tersimpan.")
                else:
                    st.error("Format file JSON cadangan tidak dikenali.")
            except Exception as exc:
                st.error(f"Gagal membaca file cadangan: {exc}")


# ============================================================================
# 3. FUNGSI PEMBANTU FILTER CLIENT-SIDE & CACHE EKSPOR
# ============================================================================
def filter_dataframe_client_side(
    df: pd.DataFrame,
    keyword_query: str,
    selected_instansi: List[str],
    salary_range_rp: Tuple[int, int],
    max_dataset_salary: int,
    include_unlisted_salary: bool,
    only_disabilitas: bool,
    sort_option: str,
) -> pd.DataFrame:
    """
    Menyaring dan mengurutkan DataFrame di memori (client-side) secara instan
    tanpa melakukan request ulang ke server BKN.
    """
    if df.empty:
        return df.copy()

    mask = pd.Series(True, index=df.index)

    if keyword_query.strip():
        tokens = [t for t in keyword_query.strip().lower().split() if t]
        searchable_cols = [
            col
            for col in (
                "Instansi",
                "Jabatan",
                "Unit Penempatan",
                "Kualifikasi Pendidikan",
                "Nama Seleksi",
                "Jenis Pengadaan",
                "Jenis Formasi",
                "Deskripsi Pekerjaan",
                "Persyaratan Administrasi",
            )
            if col in df.columns
        ]
        row_total = len(df)
        for token in tokens:
            token_match = pd.Series(False, index=df.index)
            for col in searchable_cols:
                col_s = df[col]
                uniq_vals = col_s.dropna().unique()
                if len(uniq_vals) * 4 < row_total:
                    hit_set = {u for u in uniq_vals if token in str(u).lower()}
                    if hit_set:
                        token_match |= col_s.isin(hit_set)
                else:
                    token_match |= col_s.astype(str).str.contains(
                        token, case=False, regex=False, na=False
                    )
            mask &= token_match

    if selected_instansi and "Instansi" in df.columns:
        mask &= df["Instansi"].isin(selected_instansi)

    # Filter rentang gaji interaktif (Gaji Min s.d. Gaji Maks)
    sel_min, sel_max = salary_range_rp
    is_range_active = max_dataset_salary > 0 and (sel_min > 0 or sel_max < max_dataset_salary)
    if (is_range_active or not include_unlisted_salary) and {
        "Gaji Minimum (Rp)",
        "Gaji Maksimum (Rp)",
    }.issubset(df.columns):
        g_min = df["Gaji Minimum (Rp)"].fillna(0).astype(int)
        g_max = df["Gaji Maksimum (Rp)"].fillna(0).astype(int)
        eff_min = g_min.where(g_min > 0, g_max)
        eff_max = g_max.where(g_max > 0, g_min)
        has_salary = eff_max > 0

        in_range = has_salary & (eff_max >= sel_min) & (eff_min <= sel_max)
        if include_unlisted_salary:
            mask &= in_range | (~has_salary)
        else:
            mask &= in_range

    if only_disabilitas and "Ramah Disabilitas" in df.columns:
        mask &= df["Ramah Disabilitas"].astype(str).str.upper().eq("YA")

    filtered = df.loc[mask].copy()

    sort_map: Dict[str, Tuple[str, bool] | None] = {
        "Default (Urutan API)": None,
        "Gaji Maksimum Tertinggi": ("Gaji Maksimum (Rp)", False),
        "Gaji Minimum Tertinggi": ("Gaji Minimum (Rp)", False),
        "Kuota Formasi Terbanyak": ("Kuota Formasi", False),
        "Nama Instansi (A-Z)": ("Instansi", True),
    }
    sort_spec = sort_map.get(sort_option)
    if sort_spec and sort_spec[0] in filtered.columns:
        col_name, ascending = sort_spec
        filtered = filtered.sort_values(by=col_name, ascending=ascending, kind="mergesort")

    return filtered.reset_index(drop=True)


def get_current_selected_indices(table_key: str, max_len: int) -> List[int]:
    """Membaca baris yang dicentang pengguna dari widget state st.dataframe."""
    widget_state = st.session_state.get(table_key, {})
    if isinstance(widget_state, dict):
        rows = widget_state.get("selection", {}).get("rows", [])
        if isinstance(rows, list):
            return [r for r in rows if isinstance(r, int) and 0 <= r < max_len]
    return []


@st.cache_data(ttl=900, show_spinner=False, max_entries=8)
def load_available_events(spf_url: str, is_demo: bool) -> List[Dict[str, str]]:
    """Memuat daftar event seleksi aktif dari `/portal/api/event` (di-cache 15 menit)."""
    if is_demo:
        return [{"event_id": "demo-2026", "nama_event": "Seleksi CASN Nasional 2026 (Simulasi)"}]
    try:
        return get_available_events(spf_url=spf_url)
    except SSCASNFetchError:
        return []


@st.cache_data(ttl=900, show_spinner=False, max_entries=16)
def load_pendidikan_dropdown_options(
    spf_url: str,
    is_demo: bool,
    event_id: str = "",
    schema_ver: str = _TARGET_SCHEMA_VERSION,
) -> List[str]:
    """Memuat daftar jurusan resmi BKN 2026 untuk dropdown autocomplete tanpa klik tombol Cek kode."""
    _ = schema_ver
    if is_demo:
        return sorted(COMMON_PENDIDIKAN_PRESETS.keys())
    return get_available_pendidikan_options(spf_url=spf_url, event_id=event_id)


@st.cache_data(ttl=900, show_spinner=False, max_entries=16)
def load_instansi_jabatan_options(
    spf_url: str, is_demo: bool, event_id: str = ""
) -> Tuple[List[str], List[str]]:
    """Memuat daftar rekomendasi Nama Instansi & Nama Jabatan dari cache 15 menit (0 beban API tambahan)."""
    if is_demo:
        demo_df, _ = fetch_formations_paginated(demo_mode=True)
        inst_list = sorted(
            {str(v).strip() for v in demo_df["Instansi"].dropna().unique() if str(v).strip() and str(v).strip() != "-"}
        ) if "Instansi" in demo_df.columns else []
        jab_list = sorted(
            {str(v).strip() for v in demo_df["Jabatan"].dropna().unique() if str(v).strip() and str(v).strip() != "-"}
        ) if "Jabatan" in demo_df.columns else []
        return inst_list, jab_list
    return get_available_instansi_jabatan_options(spf_url=spf_url, event_id=event_id)


@st.cache_data(ttl=900, show_spinner=False, max_entries=16)
def load_event_dataset_summary(
    spf_url: str, is_demo: bool, event_id: str = ""
) -> Dict[str, Any]:
    """Memuat ringkasan total kuota & baris formasi yang sudah masuk (tanpa beban API tambahan)."""
    if is_demo:
        demo_df, _ = fetch_formations_paginated(demo_mode=True)
        total_kuota = (
            int(pd.to_numeric(demo_df["Kuota Formasi"], errors="coerce").fillna(0).sum())
            if "Kuota Formasi" in demo_df.columns
            else 0
        )
        total_instansi = (
            len(
                {
                    str(v).strip()
                    for v in demo_df["Instansi"].dropna().unique()
                    if str(v).strip() and str(v).strip() != "-"
                }
            )
            if "Instansi" in demo_df.columns
            else 0
        )
        total_jabatan = (
            len(
                {
                    str(v).strip()
                    for v in demo_df["Jabatan"].dropna().unique()
                    if str(v).strip() and str(v).strip() != "-"
                }
            )
            if "Jabatan" in demo_df.columns
            else 0
        )
        return {
            "available": True,
            "demo_mode": True,
            "total_rows": int(len(demo_df)),
            "total_kuota": total_kuota,
            "total_instansi": total_instansi,
            "total_jabatan": total_jabatan,
            "pengadaan_kuota": {},
            "target_national": NATIONAL_TARGET_FORMATIONS,
            "updated_at": time.time(),
        }
    return get_event_dataset_summary(spf_url=spf_url, event_id=event_id)


def _render_national_progress_banner(
    summary: Dict[str, Any], event_id: str, event_name: str, is_demo: bool
) -> None:
    """Menampilkan kartu progres jumlah kuota & formasi masuk terhadap target nasional 154.052."""
    if not summary.get("available"):
        return

    total_rows = int(summary.get("total_rows", 0))
    total_kuota = int(summary.get("total_kuota", 0))
    total_instansi = int(summary.get("total_instansi", 0))
    total_jabatan = int(summary.get("total_jabatan", 0))
    target = int(summary.get("target_national") or NATIONAL_TARGET_FORMATIONS)
    compare_to_national = (
        (not is_demo)
        and (event_id in ("", ALL_EVENTS_ID) or "nasional" in event_name.lower())
        and target > 0
    )

    with st.container(border=True, key="national_progress_card"):
        left_badge = (
            ":orange-badge[:material/science: Mode Simulasi]"
            if is_demo
            else (
                f":blue-badge[:material/event: {event_name}]"
                if event_name
                else ""
            )
        )
        if compare_to_national:
            raw_pct = (total_kuota / target) * 100.0
            pct_str = f"{raw_pct:.1f}".replace(".", ",")
            right_badge = (
                f":green-badge[:material/trending_up: {pct_str}% dari {format_ribuan(target)}]"
            )
        elif is_demo:
            right_badge = ":orange-badge[:material/science: Data Simulasi]"
        else:
            right_badge = ":blue-badge[:material/cloud_done: Data Live BKN]"

        with st.container(
            horizontal=True,
            horizontal_alignment="distribute",
            vertical_alignment="center",
            gap="small",
        ):
            left_md = "**:material/monitoring: Progres Formasi Masuk SSCASN 2026**"
            if left_badge:
                left_md = f"{left_md} &nbsp; {left_badge}"
            st.markdown(left_md)
            st.markdown(right_badge)

        if compare_to_national:
            bar_val = min(max(total_kuota / target, 0.0), 1.0)
            if total_kuota <= target:
                remaining = target - total_kuota
                progress_text = (
                    f"**{format_ribuan(total_kuota)}** dari **{format_ribuan(target)}** kuota formasi "
                    f"sudah masuk (**{pct_str}%**) — sisa **{format_ribuan(remaining)}** kuota belum tayang"
                )
            else:
                excess = total_kuota - target
                progress_text = (
                    f"**{format_ribuan(total_kuota)}** dari **{format_ribuan(target)}** kuota formasi "
                    f"sudah masuk (**{pct_str}%** — +{format_ribuan(excess)} di atas target awal)"
                )
            st.progress(bar_val, text=progress_text)
            st.caption(
                f":material/list_alt: **{format_ribuan(total_rows)} baris/entri formasi** "
                f"(sesuai tampilan portal SSCASN) &nbsp;•&nbsp; "
                f":material/apartment: **{format_ribuan(total_instansi)} instansi** tayang &nbsp;•&nbsp; "
                f":material/work: **{format_ribuan(total_jabatan)} jabatan** &nbsp;•&nbsp; "
                "*Sinkron otomatis tiap 15 menit dari API BKN*"
            )
        else:
            extra_note = (
                ""
                if is_demo
                else (
                    f" &nbsp;•&nbsp; *Pilih **Seleksi CASN Nasional 2026** atau **Semua Event Seleksi** "
                    f"untuk progres terhadap target nasional {format_ribuan(target)}*"
                )
            )
            st.caption(
                f":material/groups: **{format_ribuan(total_kuota)} kuota/kursi** &nbsp;•&nbsp; "
                f":material/list_alt: **{format_ribuan(total_rows)} baris/entri formasi** &nbsp;•&nbsp; "
                f":material/apartment: **{format_ribuan(total_instansi)} instansi** tayang &nbsp;•&nbsp; "
                f":material/work: **{format_ribuan(total_jabatan)} jabatan**{extra_note}"
            )


# ============================================================================
# 4. SIDEBAR: PANEL KONTROL PENCARIAN DINAMIS (FR-1 & NFR-2)
# ============================================================================
_pending_preset_msg = st.session_state.pop("_pending_preset_toast", "")
if _pending_preset_msg:
    st.toast(_pending_preset_msg, icon=":material/bolt:")

with st.sidebar:
    sidebar_saved_cnt = len(st.session_state.get("saved_formations", {}))
    st.button(
        f"Formasi Tersimpan ({format_ribuan(sidebar_saved_cnt)})",
        icon=":material/bookmarks:",
        type="primary" if sidebar_saved_cnt > 0 else "secondary",
        width="stretch",
        key="btn_sidebar_open_saved",
        on_click=_open_saved_tab_callback,
        help="Buka tab Formasi Tersimpan untuk melihat daftar simpanan dan membandingkan 2 formasi.",
    )
    st.divider()
    user_presets: List[Dict[str, str]] = st.session_state.get("user_quick_presets", [])
    st.subheader(f":material/bolt: Pintasan 1-Klik ({len(user_presets)}/{MAX_QUICK_PRESETS})")
    if not user_presets:
        st.caption(
            "Belum ada pintasan tersimpan. Atur filter di bawah lalu centang "
            "**Simpan sebagai Pintasan 1-Klik** sebelum klik **Cari**."
        )
    else:
        for idx_q, preset_item in enumerate(user_presets):
            with st.container(
                horizontal=True,
                gap="xxsmall",
                vertical_alignment="center",
                wrap=False,
                key=f"quick_preset_row_{idx_q}",
            ):
                st.button(
                    preset_item["label"],
                    icon=":material/rocket_launch:",
                    type="primary",
                    key=f"btn_quick_sidebar_{idx_q}",
                    width="stretch",
                    wrap=True,
                    on_click=_apply_quick_preset,
                    args=(preset_item,),
                    help=f"Klik 1x untuk langsung mencari: {preset_item['label']}",
                )
                st.button(
                    ":material/delete:",
                    type="secondary",
                    key=f"btn_del_quick_sidebar_{idx_q}",
                    width="content",
                    on_click=_delete_quick_preset,
                    args=(idx_q,),
                    help="Hapus pintasan 1-klik ini",
                )

    st.divider()
    st.subheader(":material/travel_explore: Parameter Pencarian")
    st.caption(
        "Pilih atau ketik kualifikasi pendidikan dan filter opsional, lalu klik **Cari & Tarik Data Formasi**."
    )

    active_spf_for_opts = st.session_state.get("input_spf_url_2026", DEFAULT_SPF_URL)
    active_demo_for_opts = bool(st.session_state.get("toggle_demo_mode", False))

    available_events = load_available_events(
        spf_url=active_spf_for_opts,
        is_demo=active_demo_for_opts,
    )
    if available_events:
        event_option_ids = [ev["event_id"] for ev in available_events]
        event_label_map = {ev["event_id"]: ev["nama_event"] for ev in available_events}
        if not active_demo_for_opts and len(available_events) > 1:
            event_option_ids.append(ALL_EVENTS_ID)
            event_label_map[ALL_EVENTS_ID] = f"{ALL_EVENTS_LABEL} ({len(available_events)} Event)"
    else:
        event_option_ids = [""]
        event_label_map = {"": "Otomatis (Seleksi CASN Nasional 2026)"}

    cur_event_state = st.session_state.get("select_event_id")
    if cur_event_state is not None and cur_event_state not in event_option_ids:
        st.session_state["select_event_id"] = event_option_ids[0]

    selected_event_id = st.selectbox(
        "Event Seleksi",
        options=event_option_ids,
        index=0,
        format_func=lambda eid: event_label_map.get(eid, eid),
        key="select_event_id",
        help=(
            "Pilih event seleksi BKN 2026 (default: Seleksi CASN Nasional 2026 seperti portal resmi SSCASN). "
            "Pilih 'Semua Event Seleksi' untuk menggabungkan seluruh event aktif."
        ),
    )
    selected_event_name = event_label_map.get(selected_event_id, "")
    st.session_state["_active_event_name"] = selected_event_name

    pendidikan_options = load_pendidikan_dropdown_options(
        spf_url=active_spf_for_opts,
        is_demo=active_demo_for_opts,
        event_id=selected_event_id,
    )

    pendidikan_selected = st.selectbox(
        "Kualifikasi Pendidikan",
        options=pendidikan_options,
        index=None,
        placeholder="Ketik jurusan, misal: S-1 Akuntansi, S-1 Ilmu Hukum",
        accept_new_options=True,
        filter_mode="contains",
        on_change="ignore",
        key="select_pendidikan_v3",
        help=(
            "Ketik kata kunci jurusan untuk memunculkan seluruh pilihan resmi di dropdown, "
            "kosongkan untuk semua jurusan, atau ketik bebas lalu tekan Enter."
        ),
    )
    pendidikan_input = (pendidikan_selected or "").strip()
    selected_candidate_code = ""

    st.divider()
    st.subheader(":material/filter_alt: Filter Tambahan (Opsional)")

    jenis_pengadaan = st.selectbox(
        "Jenis Pengadaan",
        options=list(JENIS_PENGADAAN_OPTIONS.keys()),
        index=0,
        key="select_jenis_pengadaan",
        on_change="ignore",
    )
    jenis_formasi = st.selectbox(
        "Jenis Formasi",
        options=list(JENIS_FORMASI_OPTIONS.keys()),
        index=0,
        key="select_jenis_formasi",
        on_change="ignore",
    )
    instansi_options, jabatan_options = load_instansi_jabatan_options(
        spf_url=active_spf_for_opts,
        is_demo=active_demo_for_opts,
        event_id=selected_event_id,
    )
    instansi_selected = st.selectbox(
        "Nama Instansi",
        options=instansi_options,
        index=None,
        placeholder="Ketik instansi, misal: Kementerian Keuangan, BRIN",
        accept_new_options=True,
        filter_mode="contains",
        on_change="ignore",
        key="input_instansi",
        help="Pilih dari rekomendasi instansi atau ketik kata kunci bebas lalu tekan Enter.",
    )
    instansi_input = (instansi_selected or "").strip()

    jabatan_selected = st.selectbox(
        "Nama Jabatan",
        options=jabatan_options,
        index=None,
        placeholder="Ketik jabatan, misal: Pranata Komputer, Peneliti",
        accept_new_options=True,
        filter_mode="contains",
        on_change="ignore",
        key="input_jabatan",
        help="Pilih dari rekomendasi jabatan atau ketik kata kunci bebas lalu tekan Enter.",
    )
    jabatan_input = (jabatan_selected or "").strip()

    presets_count_now = len(st.session_state.get("user_quick_presets", []))
    presets_is_full = presets_count_now >= MAX_QUICK_PRESETS
    st.checkbox(
        f"Simpan sebagai Pintasan 1-Klik ({presets_count_now}/{MAX_QUICK_PRESETS})",
        value=not presets_is_full,
        key="chk_save_quick_preset",
        disabled=presets_is_full,
        on_change="ignore",
        help=(
            f"Maksimal {MAX_QUICK_PRESETS} pintasan penuh — hapus salah satu di atas jika ingin mengganti."
            if presets_is_full
            else f"Centang sebelum klik Cari untuk menyimpan kombinasi filter ini ke browser Anda (maksimal {MAX_QUICK_PRESETS})."
        ),
    )
    if presets_is_full:
        st.caption(
            f":material/info: Kuota Pintasan 1-Klik penuh ({MAX_QUICK_PRESETS}/{MAX_QUICK_PRESETS}). Hapus salah satu di atas untuk mengganti."
        )

    search_submitted = st.button(
        "Cari & Tarik Data Formasi",
        icon=":material/search:",
        type="primary",
        width="stretch",
        key="btn_search_formations",
        on_click=_on_search_submit_click,
    )

    st.divider()
    with st.expander(":material/tune: Pengaturan Lanjutan & API", expanded=False):
        demo_mode = st.toggle(
            "Gunakan Mode Simulasi (Demo Offline)",
            value=False,
            key="toggle_demo_mode",
            help=(
                "Aktifkan untuk menguji seluruh fitur eksplorasi tabel, checkbox shortlist, "
                "dan ekspor file menggunakan data simulasi CASN apabila portal BKN sedang tutup."
            ),
        )
        force_refresh_api = st.checkbox(
            "Paksa Tarik Ulang dari Server BKN (Abaikan Cache 15 Menit)",
            value=False,
            key="chk_force_refresh",
            help="Dilindungi cooldown otomatis 2 menit agar server BKN tidak terbebani saat dipakai banyak pengguna.",
        )
        spf_url_input = st.text_input(
            "URL Endpoint Formasi (SPF)",
            value=DEFAULT_SPF_URL,
            key="input_spf_url_2026",
            help="Hanya menerima URL HTTPS resmi domain *.bkn.go.id untuk keamanan publik.",
        )
        ref_pend_url_input = st.text_input(
            "URL Endpoint Referensi Pendidikan (Opsional / Legacy)",
            value=DEFAULT_REF_PENDIDIKAN_URL,
            key="input_ref_url_2026",
        )
        manual_kode_pend = st.text_input(
            "Override Kode Pendidikan (kode_ref_pend Legacy)",
            value="",
            placeholder="Kosongkan untuk endpoint 2026",
            key="input_manual_kode",
            help="Hanya digunakan untuk skema API paginasi tahun lama yang mewajibkan kode_ref_pend numerik.",
        )
        delay_range = st.slider(
            "Jeda Sopan Antar-Halaman (Detik)",
            min_value=0.3,
            max_value=3.0,
            value=(MIN_DELAY_SECONDS, MAX_DELAY_SECONDS),
            step=0.1,
            key="slider_delay",
            help="Jeda acak antar halaman paginasi agar aman dari pemblokiran server.",
        )
        max_pages_limit = st.number_input(
            "Batas Maksimum Halaman (0 = Semua)",
            min_value=0,
            max_value=1000,
            value=0,
            step=5,
            key="input_max_pages",
            help="Biarkan 0 untuk menarik seluruh halaman sampai selesai.",
        )
        extra_params_raw = st.text_input(
            "Parameter Query Tambahan (JSON)",
            value="",
            placeholder='Contoh: {"instansi_id": "..."}',
            key="input_extra_params",
        )


# ============================================================================
# 5. HEADER UTAMA & EKSEKUSI PENARIKAN API DENGAN PROGRES REAL-TIME
# ============================================================================
st.title("SSCASN Interactive Formation Explorer")
st.caption(
    "Eksplorasi seluruh data formasi CASN / CPNS / PPPK lintas halaman dalam satu tabel interaktif, "
    "saring secara instan di sisi klien, centang formasi incaran (shortlist), dan unduh ke CSV, Excel (.xlsx), atau JSON."
)
national_progress_slot = st.container()

auto_triggered = bool(st.session_state.pop("_auto_trigger_search", False))
if search_submitted or auto_triggered:
    parsed_extra_params: Dict[str, Any] = {}
    valid_json_params = True
    if extra_params_raw.strip():
        try:
            loaded_json = json.loads(extra_params_raw.strip())
            if isinstance(loaded_json, dict):
                parsed_extra_params = loaded_json
            else:
                st.error(
                    'Gunakan format objek JSON seperti `{"instansi_id": "..."}`.',
                    title="Parameter tambahan tidak valid",
                )
                valid_json_params = False
        except json.JSONDecodeError as exc:
            st.error(
                f"Detail kesalahan JSON: {exc}",
                title="Format JSON tidak valid",
            )
            valid_json_params = False

    if valid_json_params:
        effective_pendidikan_query = selected_candidate_code or pendidikan_input
        st.toast("Memulai penarikan data formasi SSCASN...", icon=":material/sync:")

        with st.status("Sedang menarik data formasi dari portal SSCASN...", expanded=True) as status_box:
            progress_bar = st.progress(0.0, text="Menyiapkan koneksi dan resolusi parameter...")
            progress_log = st.empty()

            def _update_ui_progress(prog: PaginationProgress) -> None:
                progress_log.markdown(f":material/sync: **{prog.message}**")
                if prog.total_records and prog.total_records > 0:
                    ratio = min(prog.fetched_records / prog.total_records, 1.0)
                    pct = int(ratio * 100)
                    progress_bar.progress(
                        ratio,
                        text=(
                            f"Progres: {pct}% "
                            f"({format_ribuan(prog.fetched_records)} / {format_ribuan(prog.total_records)} formasi)"
                        ),
                    )
                else:
                    pseudo_ratio = min(0.15 + (prog.current_page * 0.08), 0.92)
                    progress_bar.progress(
                        pseudo_ratio,
                        text=f"Halaman {prog.current_page} ({format_ribuan(prog.fetched_records)} formasi ditarik)",
                    )

            loading_skeleton_slot = st.skeleton(height=260)

            try:
                df_result, meta_result = fetch_formations_paginated(
                    pendidikan_query=effective_pendidikan_query,
                    jenis_pengadaan=jenis_pengadaan,
                    jenis_formasi=jenis_formasi,
                    instansi_keyword=instansi_input,
                    jabatan_keyword=jabatan_input,
                    event_id=selected_event_id,
                    event_name=selected_event_name,
                    spf_url=spf_url_input,
                    ref_pendidikan_url=ref_pend_url_input,
                    manual_kode_pend=manual_kode_pend,
                    min_delay=float(delay_range[0]),
                    max_delay=float(delay_range[1]),
                    max_pages=int(max_pages_limit),
                    extra_params=parsed_extra_params,
                    demo_mode=demo_mode,
                    force_refresh=force_refresh_api,
                    progress_callback=_update_ui_progress,
                )

                loading_skeleton_slot.empty()
                progress_bar.progress(1.0, text="Selesai! Seluruh data berhasil dimuat ke memori.")
                st.session_state["df_formations"] = df_result
                st.session_state["search_meta"] = meta_result
                st.session_state["table_version"] += 1
                if force_refresh_api and not meta_result.get("demo_mode"):
                    load_event_dataset_summary.clear()
                _request_tab_jump("explore")

                # Sinkronkan parameter ke URL agar tahan refresh (F5) & bisa di-bookmark 1-sentuh
                if not meta_result.get("demo_mode"):
                    new_qp: Dict[str, str] = {"auto": "1"}
                    if selected_event_id:
                        new_qp["event"] = selected_event_id
                    if effective_pendidikan_query.strip():
                        new_qp["pend"] = effective_pendidikan_query.strip()
                    if jenis_pengadaan != "Semua Pengadaan":
                        new_qp["pengadaan"] = jenis_pengadaan
                    if jenis_formasi != "Semua Jenis Formasi":
                        new_qp["formasi"] = jenis_formasi
                    if instansi_input.strip():
                        new_qp["instansi"] = instansi_input.strip()
                    if jabatan_input.strip():
                        new_qp["jabatan"] = jabatan_input.strip()
                    st.query_params.clear()
                    st.query_params.update(new_qp)

                mode_badge = " (mode simulasi)" if meta_result.get("demo_mode") else ""
                status_box.update(
                    label=(
                        f"Berhasil memuat {format_ribuan(len(df_result))} formasi{mode_badge} "
                        f"dari {meta_result.get('pages_fetched', 1)} halaman "
                        f"dalam {meta_result.get('elapsed_seconds', 0)} detik"
                    ),
                    state="complete",
                    expanded=False,
                )
                st.toast(
                    f"Berhasil memuat {format_ribuan(len(df_result))} formasi!",
                    icon=":material/check_circle:",
                )
                # Otomatis tutup sidebar setelah pencarian berhasil HANYA pada tampilan mobile (<= 768px)
                t_ver = st.session_state["table_version"]
                st.html(
                    f"""
                    <script>
                    (() => {{
                        const _runId = {t_ver};
                        if (window.innerWidth > 768) return;
                        setTimeout(() => {{
                            const sb = document.querySelector('section[data-testid="stSidebar"]');
                            if (!sb || sb.getAttribute('data-collapsed') === 'true') return;
                            const btn = document.querySelector('[data-testid="stSidebarCollapseButton"] button');
                            if (btn) {{
                                btn.click();
                                return;
                            }}
                            const mainEl = document.querySelector('section[data-testid="stMain"]');
                            if (mainEl) {{
                                mainEl.dispatchEvent(new MouseEvent('mousedown', {{ bubbles: true }}));
                            }}
                        }}, 180);
                    }})();
                    </script>
                    """,
                    unsafe_allow_javascript=True,
                )
            except SSCASNFetchError as fetch_err:
                loading_skeleton_slot.empty()
                status_box.update(
                    label="Gagal menarik data dari API SSCASN",
                    state="error",
                    expanded=True,
                )
                st.error(
                    f"{fetch_err}\n\n"
                    "Jika portal SSCASN BKN sedang di luar masa pembukaan formasi atau membatasi akses jaringan, "
                    "aktifkan **Gunakan mode simulasi (demo offline)** pada menu **Pengaturan lanjutan & API** "
                    "di sidebar untuk menguji seluruh fitur tabel interaktif dan ekspor.",
                    title="Kendala koneksi / API SSCASN",
                    icon=":material/error:",
                )
            except Exception as unexpected_err:  # pragma: no cover
                loading_skeleton_slot.empty()
                status_box.update(
                    label="Terjadi kesalahan tidak terduga",
                    state="error",
                    expanded=True,
                )
                st.error(
                    f"Detail kesalahan: {unexpected_err}",
                    title="Kesalahan sistem",
                    icon=":material/error:",
                )


# ============================================================================
# 6. AREA EKSPLORASI INTERAKTIF, KPI, TABEL CHECKBOX, & DUAL EXPORT
# ============================================================================
dataset_summary = load_event_dataset_summary(
    spf_url=active_spf_for_opts,
    is_demo=active_demo_for_opts,
    event_id=selected_event_id,
)
with national_progress_slot:
    _render_national_progress_banner(
        dataset_summary,
        selected_event_id,
        selected_event_name,
        active_demo_for_opts,
    )

collapse_seq = int(st.session_state.get("_collapse_sidebar_seq", 0))
if collapse_seq != int(st.session_state.get("_last_collapsed_seq", 0)):
    st.session_state["_last_collapsed_seq"] = collapse_seq
    st.html(
        f"""
        <script>
        (() => {{
            const _seq = {collapse_seq};
            if (window.innerWidth > 768) return;
            setTimeout(() => {{
                const sb = document.querySelector('section[data-testid="stSidebar"]');
                if (!sb || sb.getAttribute('data-collapsed') === 'true') return;
                const btn = document.querySelector('[data-testid="stSidebarCollapseButton"] button');
                if (btn) {{
                    btn.click();
                    return;
                }}
                const mainEl = document.querySelector('section[data-testid="stMain"]');
                if (mainEl) {{
                    mainEl.dispatchEvent(new MouseEvent('mousedown', {{ bubbles: true }}));
                }}
            }}, 180);
        }})();
        </script>
        """,
        unsafe_allow_javascript=True,
    )

jump_seq = int(st.session_state.get("_tab_jump_seq", 0))
if jump_seq != int(st.session_state.get("_last_tab_jump_seq", 0)):
    st.session_state["_last_tab_jump_seq"] = jump_seq
    target_nth = 2 if st.session_state.get("nav_main_menu") == "saved" else 1
    st.html(
        f"""
        <script>
        (() => {{
            const _jseq = {jump_seq};
            setTimeout(() => {{
                const tabEl = document.querySelector('.st-key-main_nav_tabs [data-testid="stTab"]:nth-child({target_nth})');
                if (tabEl && tabEl.getAttribute('aria-selected') !== 'true') {{
                    tabEl.dispatchEvent(new PointerEvent('pointerdown', {{ bubbles: true, pointerType: 'mouse', button: 0 }}));
                    tabEl.dispatchEvent(new MouseEvent('mousedown', {{ bubbles: true, button: 0 }}));
                    tabEl.dispatchEvent(new PointerEvent('pointerup', {{ bubbles: true, pointerType: 'mouse', button: 0 }}));
                    tabEl.dispatchEvent(new MouseEvent('mouseup', {{ bubbles: true, button: 0 }}));
                    tabEl.click();
                }}
            }}, 80);
        }})();
        </script>
        """,
        unsafe_allow_javascript=True,
    )

saved_total_count = len(st.session_state.get("saved_formations", {}))
explore_tab_label = ":material/travel_explore: Eksplorasi Formasi"
saved_tab_label = (
    f":material/bookmarks: Formasi Tersimpan ({format_ribuan(saved_total_count)})"
    if saved_total_count > 0
    else ":material/bookmarks: Formasi Tersimpan"
)
default_tab_label = (
    saved_tab_label
    if st.session_state.get("nav_main_menu") == "saved"
    else explore_tab_label
)
tab_explore, tab_saved = st.tabs(
    [explore_tab_label, saved_tab_label],
    default=default_tab_label,
    key="main_nav_tabs",
)

with tab_explore:
    df_master: pd.DataFrame | None = st.session_state.get("df_formations")
    meta_info: Dict[str, Any] = st.session_state.get("search_meta", {})

    if df_master is None:
        st.info(
            "Pilih **Kualifikasi Pendidikan** dan filter opsional di panel sebelah kiri lalu klik "
            "**Cari & Tarik Data Formasi**.\n\n"
            "Tips: Centang **Simpan sebagai Pintasan 1-Klik** sebelum mencari untuk membuat tombol "
            f"pintasan pribadi di browser Anda (maksimal {MAX_QUICK_PRESETS}), atau bookmark URL browser setelah pencarian.",
            title="Belum Ada Data Formasi Dimuat",
            icon=":material/info:",
        )
        main_user_presets: List[Dict[str, str]] = st.session_state.get("user_quick_presets", [])
        if main_user_presets:
            with st.container(horizontal=True):
                for idx_q, preset_item in enumerate(main_user_presets):
                    st.button(
                        preset_item["label"],
                        icon=":material/bolt:",
                        key=f"btn_quick_main_{idx_q}",
                        type="primary",
                        on_click=_apply_quick_preset,
                        args=(preset_item,),
                    )
    elif df_master.empty:
        st.warning(
            "Coba longgarkan filter *Nama Instansi*, *Nama Jabatan*, atau periksa kembali *Kualifikasi Pendidikan*.",
            title="Tidak Ditemukan Formasi yang Cocok",
            icon=":material/search_off:",
        )
    else:
        mode_badge_md = (
            ":orange-badge[:material/science: Mode Simulasi Offline]"
            if meta_info.get("demo_mode")
            else ":green-badge[:material/cloud_done: Live API SSCASN BKN]"
        )
        event_badge_md = (
            f" &nbsp; :blue-badge[:material/event: {meta_info.get('event_name')}]"
            if meta_info.get("event_name")
            else ""
        )
        st.markdown(
            f"{mode_badge_md}{event_badge_md} &nbsp; **Kualifikasi:** `{meta_info.get('resolved_pendidikan', '-')}` "
            f"&nbsp;|&nbsp; **Total Ditarik:** `{format_ribuan(meta_info.get('raw_fetched_count', len(df_master)))}` baris "
            f"({meta_info.get('pages_fetched', 1)} halaman, {meta_info.get('elapsed_seconds', 0)} detik)"
        )

        kpi_placeholder = st.container()

        # ------------------------------------------------------------------------
        # FR-3.2: Panel Filter Kata Kunci Lokal & Range Slider Gaji Interaktif
        # ------------------------------------------------------------------------
        with st.container(border=True):
            st.markdown("**:material/bolt: Filter & Pengurutan Instan (Client-Side — Tanpa Reload API)**")
            f_col1, f_col2, f_col3 = st.columns([2.2, 1.5, 1.3])
            with f_col1:
                client_keyword = st.text_input(
                    "Cari Cepat Lokasi, Unit Penempatan, Jabatan, atau Instansi",
                    value="",
                    placeholder="Ketik kata kunci (misal: Bandung, Direktorat Pajak, Pranata, Cumlaude)...",
                    key="client_keyword_search",
                )
            with f_col2:
                available_instansi = sorted(df_master["Instansi"].dropna().unique().tolist())
                selected_instansi_filter = st.multiselect(
                    "Saring Instansi Tertentu",
                    options=available_instansi,
                    default=[],
                    placeholder="Semua instansi hasil pencarian",
                    key="client_instansi_multiselect",
                )
            with f_col3:
                sort_choice = st.selectbox(
                    "Urutkan Berdasarkan",
                    options=[
                        "Default (Urutan API)",
                        "Gaji Maksimum Tertinggi",
                        "Gaji Minimum Tertinggi",
                        "Kuota Formasi Terbanyak",
                        "Nama Instansi (A-Z)",
                    ],
                    index=0,
                    key="client_sort_choice",
                )

            # Hitung batas atas gaji dari dataset hasil pencarian untuk Range Slider
            raw_max_salary = (
                int(df_master["Gaji Maksimum (Rp)"].max())
                if "Gaji Maksimum (Rp)" in df_master.columns and not df_master.empty
                else 0
            )
            slider_step = 500_000
            slider_upper_bound = (
                int(math.ceil(raw_max_salary / slider_step) * slider_step)
                if raw_max_salary > 0
                else 25_000_000
            )

            s_col1, s_col2 = st.columns([2.7, 2.3], vertical_alignment="bottom")
            with s_col1:
                v_key = st.session_state["table_version"]
                if raw_max_salary > 0:
                    salary_range_selected: Tuple[int, int] = st.slider(
                        "Rentang Ekspektasi Gaji / Take Home Pay (Rp)",
                        min_value=0,
                        max_value=slider_upper_bound,
                        value=(0, slider_upper_bound),
                        step=slider_step,
                        key=f"client_salary_range_v{v_key}",
                        help=(
                            "Geser titik kiri (batas bawah) dan titik kanan (batas atas) untuk menyaring "
                            "instansi yang rentang gajinya sesuai ekspektasi Anda."
                        ),
                    )
                    st.caption(
                        f":material/payments: **Rentang Aktif:** {format_rupiah(salary_range_selected[0]).replace('-', 'Rp 0')} "
                        f"s.d. {format_rupiah(salary_range_selected[1])}"
                    )
                else:
                    salary_range_selected = (0, 0)
                    st.caption(
                        ":material/info: Nominal estimasi gaji belum dicantumkan oleh instansi pada hasil pencarian ini."
                    )

            with s_col2:
                include_unlisted_salary = st.checkbox(
                    "Sertakan Formasi yang Belum Mencantumkan Nominal Gaji",
                    value=True,
                    key="client_include_unlisted_salary",
                    disabled=(raw_max_salary == 0),
                )
                only_disabilitas_filter = st.checkbox(
                    "Hanya Formasi Ramah Penyandang Disabilitas",
                    value=False,
                    key="client_only_disabilitas",
                )

        df_filtered = filter_dataframe_client_side(
            df=df_master,
            keyword_query=client_keyword,
            selected_instansi=selected_instansi_filter,
            salary_range_rp=salary_range_selected,
            max_dataset_salary=slider_upper_bound if raw_max_salary > 0 else 0,
            include_unlisted_salary=include_unlisted_salary,
            only_disabilitas=only_disabilitas_filter,
            sort_option=sort_choice,
        )

        table_widget_key = f"formations_table_v{st.session_state['table_version']}"
        pre_selected_rows = get_current_selected_indices(table_widget_key, len(df_filtered))

        # ------------------------------------------------------------------------
        # FR-3.3: Pengaturan Kolom & Tabel Interaktif Multi-Row Checkbox Selection
        # ------------------------------------------------------------------------
        hdr_col1, hdr_col2 = st.columns([3.2, 1.8], vertical_alignment="bottom")
        with hdr_col1:
            st.subheader(":material/table_view: Tabel Eksplorasi Formasi")
            st.caption(
                "Centang kotak di sisi kiri baris untuk *shortlist*. "
                "Klik dua kali sel teks panjang (seperti *Deskripsi Pekerjaan*) untuk membaca isi penuhnya."
            )

        all_available_cols = [c for c in DISPLAY_COLUMNS if c in df_filtered.columns]
        default_cols = [c for c in DEFAULT_VISIBLE_TABLE_COLUMNS if c in all_available_cols]

        with hdr_col2:
            with st.container(horizontal=True, horizontal_alignment="right"):
                st.link_button(
                    "Portal SSCASN",
                    url="https://sscasn.bkn.go.id/daftar-formasi/",
                    icon=":material/open_in_new:",
                    type="primary",
                    help="Buka halaman daftar formasi resmi SSCASN BKN di tab baru (1x klik).",
                )
                with st.popover(":material/view_column: Atur Kolom"):
                    with st.form("column_picker_form", border=False):
                        st.markdown("**Pilih Kolom yang Ditampilkan di Layar:**")
                        st.caption(
                            "Menyembunyikan kolom di layar mencegah *horizontal scrolling* berlebih. "
                            "Saat diekspor ke CSV/Excel/JSON, seluruh kolom tetap disertakan lengkap."
                        )
                        selected_visible_cols = st.multiselect(
                            "Kolom Aktif",
                            options=all_available_cols,
                            default=default_cols,
                            key="multiselect_visible_columns_v2",
                            label_visibility="collapsed",
                        )
                        st.form_submit_button("Terapkan Kolom", type="primary", width="stretch")

        active_display_cols = (
            [c for c in all_available_cols if c in selected_visible_cols]
            if selected_visible_cols
            else default_cols
        )
        df_table_view = df_filtered[active_display_cols]

        # Mode Hybrid: gunakan Pandas Styler titik ribuan untuk <= 15.000 baris,
        # dan otomatis beralih ke Native Arrow NumberColumn cepat untuk > 15.000 s.d. ratusan ribu baris.
        use_fast_arrow_grid = len(df_table_view) > STYLER_MAX_ROWS
        grid_data_input = (
            df_table_view if use_fast_arrow_grid else style_formations_for_grid(df_table_view)
        )
        if use_fast_arrow_grid:
            st.caption(
                f":material/speed: **Mode performa tinggi aktif** ({format_ribuan(len(df_table_view))} baris > "
                f"{format_ribuan(STYLER_MAX_ROWS)}): tabel dirender menggunakan *Apache Arrow Virtualization* agar "
                "tetap ringan untuk ratusan ribu formasi."
            )

        kuota_fmt = "%,d" if use_fast_arrow_grid else None
        rupiah_fmt = "Rp %,d" if use_fast_arrow_grid else None

        full_column_config = {
            "Instansi": st.column_config.TextColumn("Instansi", width=220),
            "Jabatan": st.column_config.TextColumn("Jabatan", width=230),
            "Unit Penempatan": st.column_config.TextColumn("Unit Penempatan / Lokasi", width=280),
            "Kualifikasi Pendidikan": st.column_config.TextColumn("Kualifikasi Pendidikan", width=240),
            "Nama Seleksi": st.column_config.TextColumn("Nama Seleksi", width=200),
            "Jenis Pengadaan": st.column_config.TextColumn("Pengadaan", width="small"),
            "Jenis Formasi": st.column_config.TextColumn("Jenis Formasi", width=130),
            "Kuota Formasi": st.column_config.NumberColumn("Kuota", width=85, format=kuota_fmt),
            "Gaji Minimum (Rp)": st.column_config.NumberColumn("Gaji Min (Rp)", width=145, format=rupiah_fmt),
            "Gaji Maksimum (Rp)": st.column_config.NumberColumn("Gaji Maks (Rp)", width=145, format=rupiah_fmt),
            "Rentang Usia": st.column_config.TextColumn("Usia", width=95),
            "Ramah Disabilitas": st.column_config.TextColumn("Disabilitas", width=95),
            "Deskripsi Pekerjaan": st.column_config.TextColumn(
                "Deskripsi Pekerjaan",
                width=320,
                help="Klik dua kali pada sel untuk melihat pop-up teks lengkap.",
            ),
            "Persyaratan Administrasi": st.column_config.TextColumn(
                "Persyaratan Administrasi",
                width=340,
                help="Daftar dokumen persyaratan. Klik dua kali pada sel atau buka panel detail di bawah tabel.",
            ),
            "ID Formasi": st.column_config.TextColumn("ID Formasi", width=130),
        }
        active_column_config = {
            col: cfg for col, cfg in full_column_config.items() if col in active_display_cols
        }

        selection_event: DataframeState = st.dataframe(
            grid_data_input,
            key=table_widget_key,
            hide_index=True,
            height=490,
            on_select="rerun",
            selection_mode="multi-row",
            alt="Tabel interaktif daftar formasi SSCASN dengan pemilihan baris shortlist",
            column_config=active_column_config,
        )

        selected_row_indices: List[int] = (
            list(selection_event.selection.rows)
            if selection_event and hasattr(selection_event, "selection")
            else pre_selected_rows
        )
        df_selected = (
            df_filtered.iloc[selected_row_indices].reset_index(drop=True)
            if selected_row_indices
            else df_filtered.iloc[0:0].copy()
        )

        # ------------------------------------------------------------------------
        # FR-3.1: KPI Summary Cards (Rapi, lega, tanpa angka '0' yang bertumpuk)
        # ------------------------------------------------------------------------
        total_formations_shown = len(df_filtered)
        total_quota_shown = (
            int(df_filtered["Kuota Formasi"].sum())
            if "Kuota Formasi" in df_filtered.columns and not df_filtered.empty
            else 0
        )
        unique_agencies_shown = (
            int(df_filtered["Instansi"].nunique())
            if "Instansi" in df_filtered.columns and not df_filtered.empty
            else 0
        )
        shortlisted_count = len(df_selected)
        shortlisted_quota = (
            int(df_selected["Kuota Formasi"].sum())
            if "Kuota Formasi" in df_selected.columns and not df_selected.empty
            else 0
        )

        with kpi_placeholder:
            kpi_grid = st.grid(
                4, min_column_width=150, gap="small", border=True, key="explore_kpi_grid"
            )
            with kpi_grid.cell():
                st.metric(
                    label="Total Formasi Ditampilkan",
                    value=format_ribuan(total_formations_shown),
                    icon=":material/list_alt:",
                )
                st.caption(
                    f"Dari {format_ribuan(len(df_master))} hasil pencarian utama"
                    if total_formations_shown != len(df_master)
                    else "Seluruh hasil pencarian utama"
                )
            with kpi_grid.cell():
                st.metric(
                    label="Total Kuota Kebutuhan",
                    value=format_ribuan(total_quota_shown),
                    icon=":material/groups:",
                )
                st.caption("Total alokasi kursi yang dibuka")
            with kpi_grid.cell():
                st.metric(
                    label="Instansi Membuka Lowongan",
                    value=format_ribuan(unique_agencies_shown),
                    icon=":material/account_balance:",
                )
                st.caption("Kementerian, lembaga, & pemda")
            with kpi_grid.cell():
                st.metric(
                    label="Formasi Terpilih (Shortlist)",
                    value=format_ribuan(shortlisted_count),
                    icon=":material/bookmark_star:",
                )
                if shortlisted_count > 0:
                    st.caption(
                        f":green-badge[:material/check_circle: {format_ribuan(shortlisted_quota)} Kuota Terpilih]"
                    )
                else:
                    st.caption("Centang baris tabel untuk memilih")

        # Panel Inspeksi Cepat Detail Deskripsi & Persyaratan Administrasi
        # Tanpa on_change="rerun": buka-tutup expander murni di browser (0 loading/request),
        # dan pemilihan formasi berjalan di dalam @st.fragment agar tidak me-render ulang tabel utama.
        if not df_filtered.empty:
            @st.fragment
            def _render_detail_inspector_fragment(df_scope: pd.DataFrame, table_ver: int) -> None:
                with st.expander(
                    ":material/fact_check: Lihat Detail Deskripsi Pekerjaan & Persyaratan Administrasi per Formasi",
                    expanded=False,
                ):
                    max_inspect_options = min(len(df_scope), 300)
                    if len(df_scope) > max_inspect_options:
                        st.caption(
                            f"Menampilkan {max_inspect_options} pilihan teratas. Gunakan kotak *Cari Cepat* di atas "
                            "untuk mempersempit daftar bila formasi yang dicari belum muncul di pilihan ini."
                        )
                    inspect_indices = list(range(max_inspect_options))
                    chosen_inspect_idx = st.selectbox(
                        "Pilih Formasi untuk Membaca Rincian Persyaratan Dokumennya",
                        options=inspect_indices,
                        format_func=lambda i: (
                            f"{i + 1}. {df_scope.iloc[i].get('Jabatan', '-')} — "
                            f"{df_scope.iloc[i].get('Instansi', '-')} "
                            f"({df_scope.iloc[i].get('Unit Penempatan', '-')})"
                        ),
                        key=f"select_inspect_detail_v{table_ver}",
                    )
                    if chosen_inspect_idx is not None:
                        render_formation_detail_card(df_scope.iloc[chosen_inspect_idx])
                    _render_expander_close_footer("Tutup Detail Formasi")

            _render_detail_inspector_fragment(df_filtered, st.session_state["table_version"])

        # Pratinjau Shortlist & Pembaca Deskripsi + Persyaratan Lengkap
        if shortlisted_count > 0:
            with st.container(horizontal=True):
                if st.button(
                    f"Simpan {format_ribuan(shortlisted_count)} Formasi Tercentang ke Menu Tersimpan",
                    icon=":material/bookmark_add:",
                    type="primary",
                    key="btn_save_shortlist_batch",
                ):
                    added_cnt = _save_dataframe_rows(df_selected)
                    if added_cnt > 0:
                        st.toast(
                            f"{format_ribuan(added_cnt)} formasi baru ditambahkan! "
                            "Buka tab 'Formasi Tersimpan' di atas halaman.",
                            icon=":material/bookmarks:",
                        )
                    else:
                        st.toast(
                            "Seluruh formasi tercentang sudah ada di Formasi Tersimpan.",
                            icon=":material/info:",
                        )
                    st.session_state["nav_main_menu"] = "explore"
                    st.rerun()
                if len(st.session_state.get("saved_formations", {})) > 0:
                    st.button(
                        "Buka Tab Formasi Tersimpan",
                        icon=":material/bookmarks:",
                        type="secondary",
                        key="btn_goto_saved_from_shortlist",
                        on_click=_open_saved_tab_callback,
                    )

            with st.container(border=True):
                st.markdown(
                    f"**:material/bookmark_star: Pratinjau Shortlist & Persyaratan Administrasi Lengkap "
                    f"({format_ribuan(shortlisted_count)} Formasi — Total {format_ribuan(shortlisted_quota)} Kuota)**"
                )
                preview_cols = [
                    c
                    for c in (
                        "Instansi",
                        "Jabatan",
                        "Unit Penempatan",
                        "Jenis Formasi",
                        "Kuota Formasi",
                        "Gaji Minimum (Rp)",
                        "Gaji Maksimum (Rp)",
                    )
                    if c in df_selected.columns
                ]
                st.dataframe(
                    df_selected[preview_cols]
                    if len(df_selected) > STYLER_MAX_ROWS
                    else style_formations_for_grid(df_selected[preview_cols]),
                    hide_index=True,
                    alt="Tabel pratinjau daftar formasi shortlist terpilih",
                )

                st.markdown(
                    "**Rincian Deskripsi Pekerjaan & Persyaratan Administrasi Item Terpilih (Klik untuk Membuka):**"
                )
                max_cards = min(len(df_selected), 50)
                if len(df_selected) > max_cards:
                    st.caption(
                        f"Menampilkan {max_cards} kartu detail pertama dari {format_ribuan(len(df_selected))} baris terpilih."
                    )
                for item_no, (_, row) in enumerate(df_selected.iloc[:max_cards].iterrows(), start=1):
                    exp_item_label = (
                        f"{item_no}. {row.get('Jabatan', '-')} — "
                        f"{row.get('Instansi', '-')} ({row.get('Unit Penempatan', '-')})"
                    )
                    with st.expander(exp_item_label, expanded=False):
                        render_formation_detail_card(row, item_number=item_no, key_prefix="shortlist")
                        _render_expander_close_footer("Tutup Rincian Formasi Ini")

        # ------------------------------------------------------------------------
        # FR-4: Dual-Mode Export Engine (Deferred On-Click Callables — 0 RAM/CPU saat idle!)
        # ------------------------------------------------------------------------
        st.divider()
        st.subheader(":material/download: Panel Unduh Data (Dual-Mode Exporter)")

        pendidikan_slug = str(meta_info.get("resolved_pendidikan", "formasi"))
        exp_col_all, exp_col_sel = st.columns(2)

        # Panel 1: Unduh Semua Hasil Filter (FR-4.1)
        with exp_col_all:
            with st.container(border=True, height="stretch"):
                st.markdown(
                    f"**:material/inventory_2: Unduh Semua Hasil Filter ({format_ribuan(total_formations_shown)} Formasi)**"
                )
                st.caption(
                    "Mengekspor seluruh baris & seluruh kolom sesuai pencarian utama serta filter lokal."
                )

                has_filtered_rows = not df_filtered.empty

                st.space("stretch")
                b_all1, b_all2, b_all3 = st.columns(3)
                with b_all1:
                    st.download_button(
                        label="CSV (.csv)",
                        icon=":material/csv:",
                        data=(lambda: to_csv_bytes(df_filtered)) if has_filtered_rows else b"",
                        file_name=build_export_filename(
                            "semua_hasil", "csv", pendidikan_slug, total_formations_shown
                        ),
                        mime="text/csv",
                        disabled=not has_filtered_rows,
                        on_click="ignore",
                        width="stretch",
                        type="primary" if has_filtered_rows else "secondary",
                        key="dl_all_csv",
                    )
                with b_all2:
                    st.download_button(
                        label="Excel (.xlsx)",
                        icon=":material/table:",
                        data=(
                            lambda: to_excel_bytes(
                                df_filtered, sheet_name="Semua Hasil Filter", metadata=meta_info
                            )
                        )
                        if has_filtered_rows
                        else b"",
                        file_name=build_export_filename(
                            "semua_hasil", "xlsx", pendidikan_slug, total_formations_shown
                        ),
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        disabled=not has_filtered_rows,
                        on_click="ignore",
                        width="stretch",
                        type="primary" if has_filtered_rows else "secondary",
                        key="dl_all_xlsx",
                    )
                with b_all3:
                    st.download_button(
                        label="JSON (.json)",
                        icon=":material/data_object:",
                        data=(
                            lambda: to_json_bytes(df_filtered, include_metadata=meta_info)
                        )
                        if has_filtered_rows
                        else b"",
                        file_name=build_export_filename(
                            "semua_hasil", "json", pendidikan_slug, total_formations_shown
                        ),
                        mime="application/json",
                        disabled=not has_filtered_rows,
                        on_click="ignore",
                        width="stretch",
                        type="primary" if has_filtered_rows else "secondary",
                        key="dl_all_json",
                    )

        # Panel 2: Unduh Baris Terpilih / Shortlist (FR-4.2)
        with exp_col_sel:
            with st.container(border=True, height="stretch"):
                has_selection = shortlisted_count > 0
                if has_selection:
                    st.markdown(
                        f"**:material/bookmark_added: Unduh {format_ribuan(shortlisted_count)} Formasi Terpilih (Shortlist)**"
                    )
                    st.caption(
                        f"Mengekspor khusus **{format_ribuan(shortlisted_count)} baris formasi** yang Anda centang pada tabel di atas."
                    )
                else:
                    st.markdown("**:material/bookmark_border: Unduh Formasi Terpilih (Shortlist)**")
                    st.caption(
                        "Centang minimal **1 baris** menggunakan kotak di sisi kiri tabel untuk mengaktifkan unduhan *shortlist*."
                    )

                st.space("stretch")
                b_sel1, b_sel2, b_sel3 = st.columns(3)
                with b_sel1:
                    st.download_button(
                        label=f"CSV ({format_ribuan(shortlisted_count)})",
                        icon=":material/csv:",
                        data=(lambda: to_csv_bytes(df_selected)) if has_selection else b"",
                        file_name=build_export_filename(
                            "shortlist_pilihan", "csv", pendidikan_slug, shortlisted_count
                        ),
                        mime="text/csv",
                        disabled=not has_selection,
                        on_click="ignore",
                        width="stretch",
                        type="primary" if has_selection else "secondary",
                        key="dl_sel_csv",
                    )
                with b_sel2:
                    st.download_button(
                        label=f"Excel ({format_ribuan(shortlisted_count)})",
                        icon=":material/table:",
                        data=(
                            lambda: to_excel_bytes(
                                df_selected, sheet_name="Shortlist Pilihan", metadata=meta_info
                            )
                        )
                        if has_selection
                        else b"",
                        file_name=build_export_filename(
                            "shortlist_pilihan", "xlsx", pendidikan_slug, shortlisted_count
                        ),
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        disabled=not has_selection,
                        on_click="ignore",
                        width="stretch",
                        type="primary" if has_selection else "secondary",
                        key="dl_sel_xlsx",
                    )
                with b_sel3:
                    st.download_button(
                        label=f"JSON ({format_ribuan(shortlisted_count)})",
                        icon=":material/data_object:",
                        data=(
                            lambda: to_json_bytes(df_selected, include_metadata=meta_info)
                        )
                        if has_selection
                        else b"",
                        file_name=build_export_filename(
                            "shortlist_pilihan", "json", pendidikan_slug, shortlisted_count
                        ),
                        mime="application/json",
                        disabled=not has_selection,
                        on_click="ignore",
                        width="stretch",
                        type="primary" if has_selection else "secondary",
                        key="dl_sel_json",
                    )

with tab_saved:
    _render_saved_formations_panel()

# Sinkronisasi Pintasan 1-Klik pribadi ke localStorage browser masing-masing pengguna
_ls_write_mode = bool(st.session_state.pop("_presets_dirty_write", False))
_ls_payload = (
    json.dumps(st.session_state.get("user_quick_presets", []), ensure_ascii=False)
    if _ls_write_mode
    else None
)
_PRESETS_LS_COMPONENT(
    key="presets_ls_bridge",
    data={
        "mode": "write" if _ls_write_mode else "read",
        "payload": _ls_payload,
        "nonce": st.session_state.get("_presets_session_nonce", ""),
    },
    on_raw_json_change=_on_presets_ls_change,
)
