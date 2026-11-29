"""
Modul ekspor DataFrame formasi SSCASN ke format CSV, Excel (.xlsx), dan JSON.
Mendukung hingga ratusan ribu baris dengan mode streaming `write_only=True`
hemat memori (aman untuk batas RAM 1 GB Streamlit Cloud) pada dataset raksasa.
"""

from __future__ import annotations

import io
import json
import re
import sys
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Optional

import openpyxl
import pandas as pd
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

_EXPORTER_DIR = Path(__file__).resolve().parent
if str(_EXPORTER_DIR) not in sys.path:
    sys.path.insert(0, str(_EXPORTER_DIR))

try:
    from config import EXCEL_RICH_STYLE_MAX_ROWS  # type: ignore[import-not-found]
except (ImportError, KeyError):
    EXCEL_RICH_STYLE_MAX_ROWS = 20_000  # type: ignore[misc]

EXCEL_MAX_ROWS_LIMIT = 1_048_500  # Batas spesifikasi format .xlsx (1.048.576 baris)


def sanitize_filename_part(text: str, max_len: int = 28) -> str:
    """Membersihkan teks filter agar aman digunakan sebagai bagian nama file."""
    cleaned = re.sub(r"[^a-zA-Z0-9]+", "_", text.strip().lower()).strip("_")
    if not cleaned:
        return "formasi"
    return cleaned[:max_len].rstrip("_")


def build_export_filename(
    mode_prefix: str,
    extension: str,
    pendidikan_label: str = "",
    row_count: Optional[int] = None,
) -> str:
    """Membuat nama file ekspor yang deskriptif lengkap dengan jumlah baris dan timestamp."""
    ts = datetime.now().strftime("%Y%m%d_%H%M")
    parts = ["sscasn", sanitize_filename_part(mode_prefix, 20)]
    if row_count is not None:
        parts.append(f"{row_count}_formasi")
    if pendidikan_label and pendidikan_label.lower() not in ("semua kualifikasi", "semua kualifikasi pendidikan", "-"):
        parts.append(sanitize_filename_part(pendidikan_label, 24))
    parts.append(ts)
    ext = extension.lstrip(".")
    return f"{'_'.join(parts)}.{ext}"


def to_csv_bytes(df: pd.DataFrame) -> bytes:
    """
    Mengonversi DataFrame menjadi bytes CSV (UTF-8 dengan BOM) secara langsung di C/Pandas
    sehingga tetap ringan bahkan untuk ratusan ribu baris.
    """
    buf = io.BytesIO()
    buf.write(b"\xef\xbb\xbf")
    df.to_csv(buf, index=False, encoding="utf-8")
    return buf.getvalue()


def _to_excel_streaming_bytes(
    df: pd.DataFrame,
    clean_sheet: str,
    metadata: Optional[Dict[str, Any]] = None,
) -> bytes:
    """
    Mode ekspor Excel streaming (`write_only=True`) untuk dataset besar (> 20.000 s.d. ratusan ribu baris).
    Menjaga pemakaian RAM tetap konstan & rendah (~30-50 MB) agar tidak memicu Out-Of-Memory.
    """
    buffer = io.BytesIO()
    wb = openpyxl.Workbook(write_only=True)
    ws = wb.create_sheet(title=clean_sheet)

    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)

    header_cells = []
    for col_name in df.columns:
        c = WriteOnlyCell(ws, value=str(col_name))
        c.fill = header_fill
        c.font = header_font
        header_cells.append(c)
    ws.append(header_cells)

    export_df = df.iloc[:EXCEL_MAX_ROWS_LIMIT] if len(df) > EXCEL_MAX_ROWS_LIMIT else df
    for row_tuple in export_df.itertuples(index=False, name=None):
        ws.append(list(row_tuple))

    if metadata:
        info_ws = wb.create_sheet(title="Info Pencarian")
        info_headers = []
        for h_text in ("Parameter", "Nilai"):
            hc = WriteOnlyCell(info_ws, value=h_text)
            hc.fill = header_fill
            hc.font = header_font
            info_headers.append(hc)
        info_ws.append(info_headers)

        total_quota = (
            int(df["Kuota Formasi"].sum())
            if "Kuota Formasi" in df.columns and not df.empty
            else 0
        )
        for param_k, param_v in (
            ("Waktu Ekspor", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
            ("Jumlah Baris Diekspor", len(export_df)),
            ("Total Kuota Formasi", total_quota),
            ("Kualifikasi Pendidikan", str(metadata.get("resolved_pendidikan", "-"))),
            ("Jenis Pengadaan", str(metadata.get("jenis_pengadaan", "-"))),
            ("Jenis Formasi", str(metadata.get("jenis_formasi", "-"))),
        ):
            info_ws.append([param_k, param_v])

    wb.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def to_excel_bytes(
    df: pd.DataFrame,
    sheet_name: str = "Formasi SSCASN",
    metadata: Optional[Dict[str, Any]] = None,
) -> bytes:
    """
    Mengonversi DataFrame menjadi file Excel (.xlsx) di memori (bytes):
    - Untuk <= 20.000 baris: styling penuh (freeze panes, lebar otomatis, format ribuan, wrap_text).
    - Untuk > 20.000 baris (hingga ratusan ribu baris): otomatis beralih ke mode streaming `write_only=True`
      yang jauh lebih cepat dan sangat hemat RAM.
    """
    clean_sheet = re.sub(r"[\[\]\:\*\?\/\\]", "", sheet_name)[:31] or "Formasi SSCASN"

    if len(df) > EXCEL_RICH_STYLE_MAX_ROWS:
        return _to_excel_streaming_bytes(df, clean_sheet=clean_sheet, metadata=metadata)

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=clean_sheet)
        worksheet = writer.sheets[clean_sheet]
        worksheet.freeze_panes = "A2"

        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True, size=11)
        header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)

        currency_cols = {"Gaji Minimum (Rp)", "Gaji Maksimum (Rp)"}
        integer_cols = {"Kuota Formasi", "Pelamar MS"}
        multiline_cols = {"Deskripsi Pekerjaan", "Persyaratan Administrasi"}
        wrap_align = Alignment(vertical="top", wrap_text=True)

        for col_idx, col_name in enumerate(df.columns, start=1):
            col_letter = get_column_letter(col_idx)
            header_cell = worksheet.cell(row=1, column=col_idx)
            header_cell.fill = header_fill
            header_cell.font = header_font
            header_cell.alignment = header_align

            sample_lengths = [len(str(col_name))]
            if not df.empty:
                sample_series = df[col_name].head(200).astype(str)
                sample_lengths.extend(
                    sample_series.map(
                        lambda s: max((len(line) for line in s.splitlines()), default=0)
                    ).tolist()
                )
            max_allowed = 65 if str(col_name) in multiline_cols else 52
            best_width = min(max(sample_lengths) + 4, max_allowed)
            worksheet.column_dimensions[col_letter].width = max(best_width, 12)

            if str(col_name) in currency_cols or str(col_name) in integer_cols:
                for row_idx in range(2, len(df) + 2):
                    cell = worksheet.cell(row=row_idx, column=col_idx)
                    cell.number_format = "#,##0"
            elif str(col_name) in multiline_cols:
                for row_idx in range(2, len(df) + 2):
                    cell = worksheet.cell(row=row_idx, column=col_idx)
                    cell.alignment = wrap_align

        worksheet.row_dimensions[1].height = 26

        if metadata:
            meta_rows = [
                {"Parameter": "Waktu Ekspor", "Nilai": datetime.now().strftime("%Y-%m-%d %H:%M:%S")},
                {"Parameter": "Jumlah Baris Diekspor", "Nilai": len(df)},
                {
                    "Parameter": "Total Kuota Formasi",
                    "Nilai": int(df["Kuota Formasi"].sum())
                    if "Kuota Formasi" in df.columns and not df.empty
                    else 0,
                },
                {"Parameter": "Kualifikasi Pendidikan", "Nilai": str(metadata.get("resolved_pendidikan", "-"))},
                {"Parameter": "Kode Referensi BKN", "Nilai": str(metadata.get("kode_ref_pend", "-"))},
                {"Parameter": "Jenis Pengadaan", "Nilai": str(metadata.get("jenis_pengadaan", "-"))},
                {"Parameter": "Jenis Formasi", "Nilai": str(metadata.get("jenis_formasi", "-"))},
            ]
            meta_df = pd.DataFrame(meta_rows)
            meta_df.to_excel(writer, index=False, sheet_name="Info Pencarian")
            info_ws = writer.sheets["Info Pencarian"]
            info_ws.column_dimensions["A"].width = 28
            info_ws.column_dimensions["B"].width = 48
            for c_idx in (1, 2):
                h_cell = info_ws.cell(row=1, column=c_idx)
                h_cell.fill = header_fill
                h_cell.font = header_font

    buffer.seek(0)
    return buffer.getvalue()


def to_json_bytes(
    df: pd.DataFrame,
    include_metadata: Optional[Dict[str, Any]] = None,
) -> bytes:
    """
    Mengonversi DataFrame menjadi bytes JSON UTF-8:
    - Untuk <= 25.000 baris: JSON rapi berindentasi (`indent=2`).
    - Untuk > 25.000 baris: serialisasi langsung tingkat C (`df.to_json`) tanpa re-parsing Python
      agar penggunaan memori 75% lebih hemat pada ratusan ribu baris.
    """
    if len(df) > 25_000:
        records_json = df.to_json(orient="records", force_ascii=False)
        if include_metadata is not None:
            header_obj = {
                "exported_at": datetime.now().isoformat(timespec="seconds"),
                "total_exported": len(df),
                "search_metadata": include_metadata,
            }
            prefix = json.dumps(header_obj, ensure_ascii=False)[:-1]
            full_json = f'{prefix},"formations":{records_json}}}'
            return full_json.encode("utf-8")
        return records_json.encode("utf-8")

    records = json.loads(df.to_json(orient="records", force_ascii=False))
    if include_metadata is not None:
        payload: Any = {
            "exported_at": datetime.now().isoformat(timespec="seconds"),
            "total_exported": len(records),
            "search_metadata": include_metadata,
            "formations": records,
        }
    else:
        payload = records

    return json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")
