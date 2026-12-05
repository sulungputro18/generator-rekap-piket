# -*- coding: utf-8 -*-
"""Aplikasi web Generator Rekap Piket Pamulang."""
from __future__ import annotations
import calendar
import io
import os
import tempfile
from pathlib import Path

import pandas as pd
import streamlit as st
from openpyxl import load_workbook

from generator_rekap_universal import (
    MONTH_NAME, read_workbook, build_report, WEEKDAYS,
)

st.set_page_config(page_title="Generator Rekap Piket Pamulang", page_icon="📊", layout="wide")

# Private access is enforced by Streamlit Community Cloud's private-app viewer list.
# This app deliberately does not use a shared password.


def add_leave_plan(output_path: str, uploaded_file, month: int, year: int):
    """Append the selected month's raw leave-plan data without interpreting it."""
    if uploaded_file is None:
        return None
    uploaded_file.seek(0)
    wb = load_workbook(uploaded_file, data_only=True, read_only=False)
    target_ws = None
    for ws in wb.worksheets:
        title_year = ''.join(ch for ch in str(ws.title) if ch.isdigit())
        if title_year == str(year):
            target_ws = ws
            break
    if target_ws is None:
        wb.close()
        return f"Sheet tahun {year} tidak ditemukan di file skema cuti. Data skema cuti tidak ditambahkan."

    month_col = None
    for col in range(5, target_ws.max_column + 1):
        val = str(target_ws.cell(4, col).value or '').strip().casefold()
        if val == MONTH_NAME[month].casefold():
            month_col = col
            break
    if month_col is None:
        wb.close()
        return f"Kolom bulan {MONTH_NAME[month]} tidak ditemukan di skema cuti."

    rows = []
    for r in range(5, target_ws.max_row + 1):
        name = target_ws.cell(r, 1).value
        if name is None or not str(name).strip():
            continue
        rows.append([
            str(name).strip(),
            target_ws.cell(r, 2).value,
            target_ws.cell(r, 3).value,
            target_ws.cell(r, 4).value,
            target_ws.cell(4, month_col).value,
            target_ws.cell(r, month_col).value,
        ])
    wb.close()

    out_wb = load_workbook(output_path)
    ws = out_wb.create_sheet("Rencana Cuti")
    ws.append([f"RENCANA CUTI — {MONTH_NAME[month].upper()} {year}"])
    ws.append(["Catatan: isi kolom rencana disalin apa adanya dari file skema cuti; tidak otomatis dianggap cuti yang sudah diambil."])
    ws.append(["Nama", "Profesi", "Total Cuti", "Sisa Cuti", "Bulan", "Rencana pada file sumber"])
    for row in rows:
        ws.append(row)
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    for cell in ws[3]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F2937")
        cell.alignment = Alignment(wrap_text=True, horizontal="center")
    ws.merge_cells("A1:F1")
    ws["A1"].font = Font(size=15, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="1F2937")
    ws.merge_cells("A2:F2")
    ws["A2"].alignment = Alignment(wrap_text=True)
    for i, width in enumerate([28, 16, 14, 14, 16, 30], 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A4"
    ws.sheet_view.showGridLines = False
    out_wb.save(output_path)
    out_wb.close()
    return None


def render_login_hint():
    st.info("Aplikasi ini dirancang untuk akses pribadi melalui undangan email Streamlit. Masuk menggunakan email/Google yang menerima undangan dari pemilik aplikasi.")


st.title("📊 Generator Rekap Piket Pamulang")
st.caption("Pilih file Excel, tentukan bulan dan tahun, lalu unduh rekap dalam format Excel.")

with st.sidebar:
    st.header("Cara menggunakan")
    st.markdown("1. Masukkan file Excel piket.\n2. Pilih bulan dan tahun.\n3. Tekan **Buat Rekap**.\n4. Periksa hasil dan unduh Excel.")
    st.divider()
    st.caption("File yang diunggah diproses sementara untuk membuat laporan. Aplikasi tidak menyediakan penyimpanan arsip file sumber.")

source_files = st.file_uploader(
    "1. Unggah file Excel jadwal piket (.xlsx)",
    type=["xlsx"], accept_multiple_files=True,
    help="Boleh pilih satu atau beberapa file jika data personel tersebar di beberapa workbook."
)
leave_file = st.file_uploader(
    "2. Unggah skema cuti (opsional, .xlsx)",
    type=["xlsx"], accept_multiple_files=False,
    help="Jika diunggah, aplikasi menyalin kolom rencana cuti bulan terpilih ke sheet terpisah."
)

col1, col2, col3 = st.columns([1, 1, 1])
with col1:
    month = st.selectbox("3. Bulan", options=list(range(1, 13)), format_func=lambda x: MONTH_NAME[x], index=10)
with col2:
    year = st.number_input("4. Tahun", min_value=2020, max_value=2100, value=2026, step=1)
with col3:
    filter_mode = st.selectbox(
        "5. Hari yang dihitung",
        options=["Selasa–Sabtu (aturan generator lama)", "Semua hari"],
        index=0,
        help="Mode lama hanya menghitung Selasa sampai Sabtu. Pilih Semua hari jika ingin menghitung Minggu dan Senin juga."
    )

st.info("Catatan: beberapa sheet jadwal memakai siklus tanggal 26 sampai 25 bulan berikutnya. Generator mencari tanggal di semua sheet, jadi satu bulan kalender bisa berasal dari dua sheet.")

if st.button("Buat Rekap", type="primary", use_container_width=True, disabled=not source_files):
    if not source_files:
        st.error("Unggah minimal satu file jadwal piket.")
    else:
        all_events, all_issues, all_staff = [], [], set()
        temp_inputs = []
        try:
            for uploaded in source_files:
                suffix = Path(uploaded.name).suffix or ".xlsx"
                with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
                    tmp.write(uploaded.getvalue())
                    temp_inputs.append((tmp.name, uploaded.name))

            regular_days = None if filter_mode == "Semua hari" else {"selasa", "rabu", "kamis", "jumat", "sabtu"}
            progress = st.progress(0, text="Membaca file Excel...")
            for idx, (tmp_path, original_name) in enumerate(temp_inputs, 1):
                events, dates, issues, staff = read_workbook(tmp_path, int(month), int(year), regular_days)
                for event in events:
                    event["file"] = original_name
                all_events.extend(events)
                all_issues.extend([f"{original_name}: {x}" for x in issues])
                all_staff.update(staff)
                progress.progress(idx / len(temp_inputs), text=f"Membaca {original_name}...")

            output_name = f"Rekap_Piket_{MONTH_NAME[int(month)]}_{int(year)}.xlsx"
            with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as out_tmp:
                output_path = out_tmp.name
            source_label = ", ".join(name for _, name in temp_inputs)
            unique_count, duplicate_count, conflict_count = build_report(
                all_events, int(month), int(year), output_path, source_label,
                all_issues, sorted(all_staff)
            )
            leave_warning = add_leave_plan(output_path, leave_file, int(month), int(year))
            with open(output_path, "rb") as f:
                result_bytes = f.read()

            st.session_state["rekap_result"] = {
                "bytes": result_bytes,
                "name": output_name,
                "unique": unique_count,
                "duplicates": duplicate_count,
                "conflicts": conflict_count,
                "staff": len(all_staff),
                "issues": all_issues,
                "leave_warning": leave_warning,
                "month": MONTH_NAME[int(month)],
                "year": int(year),
            }
            progress.empty()
        except Exception as exc:
            st.error(f"Gagal memproses file: {exc}")
            st.exception(exc)
        finally:
            for tmp_path, _ in temp_inputs:
                try: os.remove(tmp_path)
                except OSError: pass
            if 'output_path' in locals():
                try: os.remove(output_path)
                except OSError: pass

result = st.session_state.get("rekap_result")
if result:
    st.divider()
    st.subheader(f"Hasil Rekap {result['month']} {result['year']}")
    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Personel terdeteksi", result["staff"])
    m2.metric("Kejadian unik", result["unique"])
    m3.metric("Duplikat diabaikan", result["duplicates"])
    m4.metric("Konflik status", result["conflicts"])
    if result["conflicts"]:
        st.warning("Ada personel dengan lebih dari satu status pada tanggal yang sama. Periksa sheet Validasi.")
    if result["issues"]:
        with st.expander(f"Tanggal yang perlu diperiksa ({len(result['issues'])})"):
            for item in result["issues"]:
                st.write("• " + item)
    if result["leave_warning"]:
        st.warning(result["leave_warning"])
    elif leave_file is not None:
        st.success("Sheet Rencana Cuti berhasil ditambahkan. Isi rencana disalin apa adanya, bukan dianggap cuti yang sudah diambil.")
    if result["unique"] == 0:
        st.warning("Belum ada status yang cocok. Periksa apakah kata status di Excel sesuai dengan kategori yang dikenali.")
    st.download_button(
        "⬇️ Unduh hasil Excel",
        data=result["bytes"],
        file_name=result["name"],
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary", use_container_width=True,
    )
    st.caption("File Excel berisi sheet Rekap Bulanan, Log Kejadian, Validasi, dan (jika dipilih) Rencana Cuti.")

st.divider()
st.caption("Kategori yang dikenali: SAKIT, CUTI, CUTI HAID, TRAINING, KULIAH, dan ASMIOTA. Periksa sheet Validasi sebelum memakai laporan sebagai data resmi.")
