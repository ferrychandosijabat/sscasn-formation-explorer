"""
Modul ekspor DataFrame formasi SSCASN ke format CSV, Excel (.xlsx), dan JSON
untuk mode Unduh Semua Hasil Filter maupun Unduh Baris Terpilih (Shortlist).
"""

from __future__ import annotations

import io
import json
import re
from datetime import datetime
from typing import Any, Dict, Optional

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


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
    """
    Membuat nama file ekspor yang deskriptif lengkap dengan jumlah baris dan timestamp.
    Contoh: sscasn_terpilih_5_baris_s_1_fisika_20261129_1130.xlsx
    """
    ts = datetime.now().strftime("%Y%m%d_%H%M")
    parts = ["sscasn", sanitize_filename_part(mode_prefix, 20)]
    if row_count is not None:
        parts.append(f"{row_count}_formasi")
    if pendidikan_label and pendidikan_label.lower() not in ("semua kualifikasi", "-"):
        parts.append(sanitize_filename_part(pendidikan_label, 24))
    parts.append(ts)
    ext = extension.lstrip(".")
    return f"{'_'.join(parts)}.{ext}"


def to_csv_bytes(df: pd.DataFrame) -> bytes:
    """
    Mengonversi DataFrame menjadi bytes CSV (UTF-8 dengan BOM)
    agar langsung terbaca rapi saat dibuka di Microsoft Excel maupun teks editor.
    """
    csv_text = df.to_csv(index=False)
    return csv_text.encode("utf-8-sig")


def to_excel_bytes(
    df: pd.DataFrame,
    sheet_name: str = "Formasi SSCASN",
    metadata: Optional[Dict[str, Any]] = None,
) -> bytes:
    """
    Mengonversi DataFrame menjadi file Excel (.xlsx) di memori (bytes)
    lengkap dengan styling header, freeze panes, format angka ribuan, dan lebar kolom otomatis.
    """
    buffer = io.BytesIO()
    clean_sheet = re.sub(r"[\[\]\:\*\?\/\\]", "", sheet_name)[:31] or "Formasi SSCASN"

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=clean_sheet)
        worksheet = writer.sheets[clean_sheet]

        # Bekukan baris header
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

            # Hitung lebar kolom optimal dengan batas wajar
            sample_lengths = [len(str(col_name))]
            if not df.empty:
                sample_series = df[col_name].head(200).astype(str)
                sample_lengths.extend(
                    sample_series.map(lambda s: max((len(line) for line in s.splitlines()), default=0)).tolist()
                )
            max_allowed = 65 if str(col_name) in multiline_cols else 52
            best_width = min(max(sample_lengths) + 4, max_allowed)
            worksheet.column_dimensions[col_letter].width = max(best_width, 12)

            # Format angka ribuan untuk kolom kuota & gaji, serta wrap_text untuk kolom deskripsi/syarat
            if str(col_name) in currency_cols or str(col_name) in integer_cols:
                for row_idx in range(2, len(df) + 2):
                    cell = worksheet.cell(row=row_idx, column=col_idx)
                    cell.number_format = "#,##0"
            elif str(col_name) in multiline_cols:
                for row_idx in range(2, len(df) + 2):
                    cell = worksheet.cell(row=row_idx, column=col_idx)
                    cell.alignment = wrap_align

        worksheet.row_dimensions[1].height = 26

        # Tambahkan sheet Ringkasan Metadata bila tersedia
        if metadata:
            meta_rows = [
                {"Parameter": "Waktu Ekspor", "Nilai": datetime.now().strftime("%Y-%m-%d %H:%M:%S")},
                {"Parameter": "Jumlah Baris Diekspor", "Nilai": len(df)},
                {"Parameter": "Total Kuota Formasi", "Nilai": int(df["Kuota Formasi"].sum()) if "Kuota Formasi" in df.columns and not df.empty else 0},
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
    Mengonversi DataFrame menjadi bytes JSON UTF-8 yang rapi (indented).
    """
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

    json_str = json.dumps(payload, ensure_ascii=False, indent=2)
    return json_str.encode("utf-8")
