#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generator Rekap Piket Pamulang Universal.

Membaca workbook piket XLSX secara langsung. Setiap sheet dapat berisi satu
siklus tanggal (mis. 26 bulan sebelumnya s.d. 25 bulan berjalan).
Dependensi: openpyxl (pip install openpyxl)
"""
from __future__ import annotations

import argparse
import calendar
import re
import sys
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

MONTHS = {
    'januari': 1, 'jan': 1,
    'februari': 2, 'feb': 2,
    'maret': 3, 'mar': 3,
    'april': 4, 'apr': 4,
    'mei': 5,
    'juni': 6, 'jun': 6,
    'juli': 7, 'jul': 7,
    'agustus': 8, 'agu': 8, 'ags': 8, 'agt': 8, 'agutus': 8,
    'september': 9, 'sep': 9, 'sept': 9,
    'oktober': 10, 'okt': 10,
    'november': 11, 'nov': 11,
    'desember': 12, 'des': 12,
}

MONTH_NAME = [
    '', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni',
    'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember',
]

WEEKDAYS = ['Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu', 'Minggu']

# Status spesifik didahulukan agar kata "cuti haid" tidak salah dibaca sebagai CT.
STATUS_PATTERNS = [
    ('ASMIOTA', re.compile(r'\basmiota\b', re.I)),
    ('SAKIT', re.compile(r'^(?:sakit|cs)(?:\b|\s|[-:])', re.I)),
    ('TRAINING', re.compile(r'\btraining\b', re.I)),
    ('KULIAH', re.compile(r'\bkuliah\b', re.I)),
    ('CUTI HAID', re.compile(r'\b(?:cuti\s*haid|haid|ch)\b', re.I)),
    ('CUTI', re.compile(r'^(?:cuti|ct)(?:\b|\s|[-:])', re.I)),
]

EXCEL_EPOCH = date(1899, 12, 30)
YEAR_4_RE = re.compile(r'\b(20\d{2})\b')
YEAR_2_RE = re.compile(r'(?<!\d)(\d{2})(?!\d)')
ISO_DATE_RE = re.compile(r'^(\d{4})[/.-](\d{1,2})[/.-](\d{1,2})$')
TEXT_MONTH_RE = re.compile(
    r'(?i)(?:(?:senin|selasa|rabu|kamis|jum[’\']?at|sabtu|minggu)[,.\s/-]+)?'
    r'(\d{1,2})\s*[-/.\s]?\s*([a-z]{3,10})(?:\s*[-/.\s]?\s*(\d{2,4}))?'
)
NUMERIC_DATE_RE = re.compile(
    r'^(?:(?:senin|selasa|rabu|kamis|jum[’\']?at|sabtu|minggu)[,.\s/-]+)?'
    r'(\d{1,2})[/.-](\d{1,2})(?:[/.-](\d{2,4}))?$'
)


def norm(v):
    return re.sub(r'\s+', ' ', str(v or '').strip()).casefold()


def _norm_2digit_year(two_digit):
    y = int(two_digit)
    return 2000 + y if y < 70 else 1900 + y


def _normalize_year(yr_raw, fallback_year, month=None, target_month=None, allow_rollover=True):
    if yr_raw is not None and str(yr_raw).strip() != '':
        y = int(str(yr_raw).strip())
        return _norm_2digit_year(y) if y < 100 else y

    y = fallback_year
    if allow_rollover and month is not None and target_month is not None:
        if month - target_month > 6:
            y -= 1
        elif target_month - month > 6:
            y += 1
    return y


def _build_date(y, m, d):
    if not (1 <= m <= 12 and 1 <= d <= 31):
        return None
    try:
        return date(y, m, d)
    except ValueError:
        return None


def parse_date(value, target_year, target_month=None, context_year=None):
    if value is None:
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if 20000 <= value <= 60000:
            return EXCEL_EPOCH + timedelta(days=int(value))
        return None
    if not isinstance(value, str):
        return None

    s = re.sub(r'\s+', ' ', value.strip())
    if not s:
        return None

    fallback_yr = context_year if context_year is not None else target_year
    allow_rollover = context_year is None

    m_iso = ISO_DATE_RE.match(s)
    if m_iso:
        return _build_date(int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3)))

    m_txt = TEXT_MONTH_RE.search(s)
    if m_txt:
        day = int(m_txt.group(1))
        mon = MONTHS.get(m_txt.group(2).lower())
        yr_raw = m_txt.group(3)
        if mon:
            yr = _normalize_year(
                yr_raw,
                fallback_yr,
                month=mon,
                target_month=target_month,
                allow_rollover=(allow_rollover and yr_raw is None),
            )
            return _build_date(yr, mon, day)

    m_num = NUMERIC_DATE_RE.match(s)
    if m_num:
        day = int(m_num.group(1))
        mon = int(m_num.group(2))
        yr_raw = m_num.group(3)
        yr = _normalize_year(
            yr_raw,
            fallback_yr,
            month=mon,
            target_month=target_month,
            allow_rollover=(allow_rollover and yr_raw is None),
        )
        return _build_date(yr, mon, day)

    return None


def classify(value):
    if value is None:
        return None
    s = str(value).strip()
    if not s:
        return None
    for label, pattern in STATUS_PATTERNS:
        if pattern.search(s):
            return label
    return None


def find_header(ws):
    for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row or 1, 20)):
        vals = [norm(c.value) for c in row]
        if any(v in ('tgl', 'tanggal', 'hari/tanggal', 'hari / tanggal') for v in vals):
            return row[0].row
    return None


def detect_sheet_year(ws, target_year):
    """Mencari tahun (4 digit atau 2 digit) di seluruh sel pada sheet."""
    counts_4 = defaultdict(int)
    counts_2 = defaultdict(int)

    for row in ws.iter_rows(values_only=True):
        for val in row:
            if val is None or isinstance(val, bool):
                continue
            if isinstance(val, (datetime, date)):
                counts_4[val.year] += 1
                continue
            s = str(val).strip()
            if not s:
                continue
            if re.fullmatch(r'\d{5}(?:\.\d+)?', s):
                continue
            for m4 in YEAR_4_RE.findall(s):
                counts_4[int(m4)] += 1
            for m2 in YEAR_2_RE.findall(s):
                y2 = _norm_2digit_year(m2)
                if 2020 <= y2 <= 2035:
                    counts_2[y2] += 1

    if counts_4:
        if target_year in counts_4 and counts_4[target_year] >= max(counts_4.values()):
            return target_year
        return max(counts_4.items(), key=lambda kv: (kv[1], kv[0]))[0]

    if counts_2:
        if target_year in counts_2 and counts_2[target_year] >= max(counts_2.values()):
            return target_year
        return max(counts_2.items(), key=lambda kv: (kv[1], kv[0]))[0]

    return None


def read_workbook(path, month, year, regular_days=None):
    wb = load_workbook(path, data_only=True, read_only=False)
    events, date_seen, issues, staff_seen = [], set(), [], set()
    for ws in wb.worksheets:
        if ws.sheet_state != 'visible':
            continue
        header_row = find_header(ws)
        if not header_row:
            continue
        sheet_year = detect_sheet_year(ws, year)
        headers = [ws.cell(header_row, c).value for c in range(1, (ws.max_column or 1) + 1)]
        date_col = next(
            (i + 1 for i, h in enumerate(headers) if norm(h) in ('tgl', 'tanggal', 'hari/tanggal', 'hari / tanggal')),
            1,
        )
        reserved = {'total', 'ket', 'keterangan', 'jumlah', 'hari', 'tanggal', 'tgl'}
        staff_cols = [
            (i + 1, str(h).strip())
            for i, h in enumerate(headers)
            if i + 1 != date_col and h is not None and str(h).strip() and norm(h) not in reserved
        ]
        if not staff_cols:
            continue
        staff_seen.update(staff for _, staff in staff_cols)
        current_date = None
        for r in range(header_row + 1, (ws.max_row or header_row) + 1):
            raw_date = ws.cell(r, date_col).value
            parsed = parse_date(raw_date, year, month, context_year=sheet_year) if raw_date not in (None, '') else None
            if parsed:
                current_date = parsed
                date_seen.add(parsed)
            elif raw_date not in (None, '') and isinstance(raw_date, str) and re.search(r'\d', raw_date):
                if TEXT_MONTH_RE.search(raw_date) or NUMERIC_DATE_RE.match(raw_date.strip()):
                    issues.append(f'{ws.title}!{r}: tanggal tidak valid: {raw_date}')
                current_date = None
            if current_date is None or current_date.year != year or current_date.month != month:
                continue
            if regular_days is not None and WEEKDAYS[current_date.weekday()].casefold() not in regular_days:
                continue
            for col, staff in staff_cols:
                val = ws.cell(r, col).value
                status = classify(val)
                if status:
                    events.append({
                        'tanggal': current_date,
                        'nama': staff.strip(),
                        'status': status,
                        'nilai_asli': str(val).strip(),
                        'sheet': ws.title,
                        'baris': r,
                        'file': Path(path).name,
                    })
                    staff_seen.add(staff.strip())
    wb.close()
    return events, sorted(date_seen), issues, sorted(staff_seen)


def _format_detail_lines(person_events, statuses):
    """Mengelompokkan tanggal per status agar mudah dibaca baris demi baris."""
    if not person_events:
        return '-'
    by_status = defaultdict(list)
    for e in sorted(person_events, key=lambda x: (x['tanggal'], x['status'])):
        by_status[e['status']].append(e['tanggal'].strftime('%d-%m-%Y'))

    ordered_keys = [s for s in statuses if s in by_status] + [
        s for s in sorted(by_status.keys()) if s not in statuses
    ]
    lines = [f"{st}: {', '.join(by_status[st])}" for st in ordered_keys]
    return '\n'.join(lines)


def _format_plan_value(val):
    """Merapikan nilai rencana cuti (mis. '9,10' -> '9, 10') agar konsisten."""
    if val is None or str(val).strip() == '':
        return '-'
    s = str(val).strip()
    if ',' in s:
        parts = [p.strip() for p in s.split(',') if p.strip()]
        return ', '.join(parts) if parts else '-'
    return s


def _auto_fit_columns(ws, min_width=10, max_width=65, padding=4):
    for col in ws.columns:
        col_idx = col[0].column
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for cell in col:
            if cell.row in (1, 2):
                continue
            val = cell.value
            if val is None:
                continue
            s = str(val)
            if s.startswith('='):
                s = '12,345'
            for line in s.splitlines():
                if len(line) > max_len:
                    max_len = len(line)
        ws.column_dimensions[col_letter].width = max(min_width, min(max_width, max_len + padding))


def build_cuti_plan_sheet(wb, month, year, rows_data, notes=None):
    """Helper opsional untuk membangun sheet 'Rencana Cuti' yang rapi dan terpisah dari catatan."""
    navy = '0F172A'
    header_bg = '1E293B'
    sub_bg = 'F8FAFC'
    stripe_bg = 'F8FAFC'
    white = 'FFFFFF'
    muted_text = '94A3B8'
    body_text = '0F172A'
    sub_text = '475569'
    border_hex = 'CBD5E1'

    thin_side = Side(style='thin', color=border_hex)
    med_side = Side(style='medium', color=header_bg)
    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_border = Border(left=thin_side, right=thin_side, top=med_side, bottom=med_side)

    if 'Rencana Cuti' in wb.sheetnames:
        del wb['Rencana Cuti']
    ws = wb.create_sheet('Rencana Cuti')

    ws.merge_cells('A1:F1')
    ws['A1'] = f'RENCANA CUTI — {MONTH_NAME[month].upper()} {year}'
    ws['A1'].font = Font(name='Calibri', size=15, bold=True, color=white)
    ws['A1'].fill = PatternFill('solid', fgColor=navy)
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 34

    ws.merge_cells('A2:F2')
    ws['A2'] = 'Catatan: isi kolom rencana disalin dari file skema cuti; tidak otomatis dihitung sebagai cuti yang sudah diambil.'
    ws['A2'].font = Font(name='Calibri', size=10, italic=True, color=sub_text)
    ws['A2'].fill = PatternFill('solid', fgColor=sub_bg)
    ws['A2'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    for c in range(1, 7):
        ws.cell(2, c).border = Border(left=thin_side, right=thin_side, bottom=thin_side)
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 10

    headers = ['Nama', 'Profesi', 'Total Cuti', 'Sisa Cuti', 'Bulan', 'Rencana pada File Sumber']
    ws.row_dimensions[4].height = 28
    for c, h in enumerate(headers, 1):
        cell = ws.cell(4, c, h)
        cell.font = Font(name='Calibri', size=11, bold=True, color=white)
        cell.fill = PatternFill('solid', fgColor=header_bg)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = header_border

    for idx, item in enumerate(rows_data or [], 1):
        r = 4 + idx
        ws.row_dimensions[r].height = 21
        row_fill = PatternFill('solid', fgColor=stripe_bg) if idx % 2 == 0 else PatternFill('solid', fgColor=white)

        nama = str(item.get('nama') or '').strip()
        profesi = str(item.get('profesi') or '-').strip() or '-'
        tot_cuti = item.get('total_cuti')
        sisa_cuti = item.get('sisa_cuti')
        bulan_lbl = str(item.get('bulan') or MONTH_NAME[month].upper()).strip()
        rencana_str = _format_plan_value(item.get('rencana'))

        c1 = ws.cell(r, 1, nama)
        c1.font = Font(name='Calibri', size=11, bold=True, color=body_text)
        c1.alignment = Alignment(horizontal='left', vertical='center')

        c2 = ws.cell(r, 2, profesi)
        c2.font = Font(name='Calibri', size=11, color=body_text)
        c2.alignment = Alignment(horizontal='center', vertical='center')

        c3 = ws.cell(r, 3, tot_cuti if tot_cuti is not None and tot_cuti != '' else '-')
        c3.font = Font(name='Calibri', size=11, color=muted_text if c3.value == '-' else body_text)
        c3.alignment = Alignment(horizontal='center', vertical='center')
        if isinstance(c3.value, (int, float)):
            c3.number_format = '0'

        c4 = ws.cell(r, 4, sisa_cuti if sisa_cuti is not None and sisa_cuti != '' else '-')
        c4.font = Font(name='Calibri', size=11, bold=True, color=muted_text if c4.value == '-' else navy)
        c4.alignment = Alignment(horizontal='center', vertical='center')
        if isinstance(c4.value, (int, float)):
            c4.number_format = '0'

        c5 = ws.cell(r, 5, bulan_lbl)
        c5.font = Font(name='Calibri', size=11, color=body_text)
        c5.alignment = Alignment(horizontal='center', vertical='center')

        c6 = ws.cell(r, 6, rencana_str)
        c6.font = Font(name='Calibri', size=11, color=muted_text if rencana_str == '-' else body_text)
        c6.alignment = Alignment(horizontal='center', vertical='center')

        for cc in (c1, c2, c3, c4, c5, c6):
            cc.fill = row_fill
            cc.border = grid_border

    clean_notes = [str(n).strip() for n in (notes or []) if str(n).strip()]
    if clean_notes:
        nr = 4 + len(rows_data or []) + 1
        ws.row_dimensions[nr].height = 10
        nr += 1
        ws.row_dimensions[nr].height = 24
        ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=6)
        nh = ws.cell(nr, 1, 'Catatan Tambahan')
        nh.font = Font(name='Calibri', size=11, bold=True, color=white)
        nh.fill = PatternFill('solid', fgColor=header_bg)
        nh.alignment = Alignment(horizontal='left', vertical='center')
        for cc in range(1, 7):
            ws.cell(nr, cc).border = header_border

        for note_line in clean_notes:
            nr += 1
            ws.row_dimensions[nr].height = 20
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=6)
            nc = ws.cell(nr, 1, note_line)
            nc.font = Font(name='Calibri', size=10, italic=True, color=sub_text)
            nc.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            for cc in range(1, 7):
                ws.cell(nr, cc).fill = PatternFill('solid', fgColor=sub_bg)
                ws.cell(nr, cc).border = grid_border

    ws.freeze_panes = 'A5'
    _auto_fit_columns(ws, min_width=12, max_width=40, padding=4)
    ws.column_dimensions['A'].width = max(ws.column_dimensions['A'].width or 20, 20)
    ws.column_dimensions['F'].width = max(ws.column_dimensions['F'].width or 24, 24)
    ws.sheet_view.showGridLines = True
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.page_setup.orientation = 'landscape'
    return ws


def build_report(events, month, year, output, input_path, issues=None, all_staff=None, include_weekends=True):
    issues = issues or []
    unique = {}
    duplicates = []
    for e in events:
        key = (e['tanggal'], norm(e['nama']), e['status'])
        if key in unique:
            duplicates.append((e, unique[key]))
        else:
            unique[key] = e
    events = list(unique.values())

    by_person_day = defaultdict(list)
    for e in events:
        by_person_day[(e['tanggal'], norm(e['nama']))].append(e)
    conflicts = [v for v in by_person_day.values() if len(v) > 1]

    counts = defaultdict(lambda: defaultdict(int))
    details = defaultdict(list)
    for e in events:
        counts[e['nama']][e['status']] += 1
        details[e['nama']].append(e)

    statuses = ['SAKIT', 'CUTI', 'CUTI HAID', 'TRAINING', 'KULIAH', 'ASMIOTA']
    wb = Workbook()

    navy = '0F172A'
    header_bg = '1E293B'
    sub_bg = 'F8FAFC'
    stripe_bg = 'F8FAFC'
    total_bg = 'E2E8F0'
    white = 'FFFFFF'
    muted_text = '94A3B8'
    body_text = '0F172A'
    sub_text = '475569'
    border_hex = 'CBD5E1'

    thin_side = Side(style='thin', color=border_hex)
    med_side = Side(style='medium', color=header_bg)
    double_side = Side(style='double', color=navy)

    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_border = Border(left=thin_side, right=thin_side, top=med_side, bottom=med_side)
    total_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=double_side)

    status_fills = {
        'SAKIT': PatternFill('solid', fgColor='FEE2E2'),
        'CUTI': PatternFill('solid', fgColor='DBEAFE'),
        'CUTI HAID': PatternFill('solid', fgColor='FCE7F3'),
        'TRAINING': PatternFill('solid', fgColor='FEF3C7'),
        'KULIAH': PatternFill('solid', fgColor='E0E7FF'),
        'ASMIOTA': PatternFill('solid', fgColor='DCFCE7'),
    }
    status_fonts = {
        'SAKIT': Font(name='Calibri', size=11, bold=True, color='991B1B'),
        'CUTI': Font(name='Calibri', size=11, bold=True, color='1E40AF'),
        'CUTI HAID': Font(name='Calibri', size=11, bold=True, color='9D174D'),
        'TRAINING': Font(name='Calibri', size=11, bold=True, color='92400E'),
        'KULIAH': Font(name='Calibri', size=11, bold=True, color='3730A3'),
        'ASMIOTA': Font(name='Calibri', size=11, bold=True, color='166534'),
    }

    # =========================================================
    # SHEET 1: Rekap Bulanan
    # =========================================================
    ws = wb.active
    ws.title = 'Rekap Bulanan'

    ws.merge_cells('A1:J1')
    ws['A1'] = f'REKAP PIKET PAMULANG — {MONTH_NAME[month].upper()} {year}'
    ws['A1'].font = Font(name='Calibri', size=15, bold=True, color=white)
    ws['A1'].fill = PatternFill('solid', fgColor=navy)
    ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 34

    ws.merge_cells('A2:J2')
    ws['A2'] = (
        f"Sumber: {Path(input_path).name}   •   "
        f"Kejadian Unik: {len(events)}   •   "
        f"Duplikat Diabaikan: {len(duplicates)}   •   "
        f"Konflik Status: {len(conflicts)}"
    )
    ws['A2'].font = Font(name='Calibri', size=10, italic=True, color=sub_text)
    ws['A2'].fill = PatternFill('solid', fgColor=sub_bg)
    ws['A2'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    for c in range(1, 11):
        ws.cell(2, c).border = Border(left=thin_side, right=thin_side, bottom=thin_side)
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 10

    headers = ['No', 'Nama Personel'] + statuses + ['Total', 'Rincian Tanggal']
    ws.row_dimensions[4].height = 28
    for c, h in enumerate(headers, 1):
        cell = ws.cell(4, c, h)
        cell.font = Font(name='Calibri', size=11, bold=True, color=white)
        cell.fill = PatternFill('solid', fgColor=header_bg)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = header_border

    names = sorted(
        set(all_staff or []) | set(counts) | set(e['nama'] for e in events),
        key=str.casefold,
    )

    for idx, name in enumerate(names, 1):
        r = 4 + idx
        base_fill = PatternFill('solid', fgColor=stripe_bg) if idx % 2 == 0 else PatternFill('solid', fgColor=white)

        c_no = ws.cell(r, 1, idx)
        c_no.font = Font(name='Calibri', size=10, color=sub_text)
        c_no.alignment = Alignment(horizontal='center', vertical='top')
        c_no.number_format = '0'
        c_no.fill = base_fill
        c_no.border = grid_border

        c_name = ws.cell(r, 2, name)
        c_name.font = Font(name='Calibri', size=11, bold=True, color=body_text)
        c_name.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
        c_name.fill = base_fill
        c_name.border = grid_border

        for j, st in enumerate(statuses, 3):
            val_cnt = counts[name][st]
            c_st = ws.cell(r, j, val_cnt)
            c_st.alignment = Alignment(horizontal='center', vertical='top')
            c_st.number_format = '#,##0;-#,##0;0'
            c_st.border = grid_border
            if val_cnt > 0:
                c_st.fill = status_fills.get(st, base_fill)
                c_st.font = status_fonts.get(st, Font(name='Calibri', size=11, bold=True, color=body_text))
            else:
                c_st.fill = base_fill
                c_st.font = Font(name='Calibri', size=10, color=muted_text)

        total_col = 3 + len(statuses)
        c_tot = ws.cell(r, total_col, f'=SUM(C{r}:H{r})')
        c_tot.font = Font(name='Calibri', size=11, bold=True, color=navy)
        c_tot.alignment = Alignment(horizontal='center', vertical='top')
        c_tot.number_format = '#,##0'
        c_tot.fill = PatternFill('solid', fgColor='F1F5F9')
        c_tot.border = grid_border

        detail_text = _format_detail_lines(details[name], statuses)
        c_det = ws.cell(r, total_col + 1, detail_text)
        c_det.font = Font(name='Calibri', size=10, color=muted_text if detail_text == '-' else body_text)
        c_det.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
        c_det.fill = base_fill
        c_det.border = grid_border

        line_count = detail_text.count('\n') + 1 if detail_text != '-' else 1
        ws.row_dimensions[r].height = max(22, line_count * 16 + 6)

    last_data_row = 4 + len(names)
    if names:
        tot_row = last_data_row + 1
        ws.row_dimensions[tot_row].height = 25

        c_tot_no = ws.cell(tot_row, 1, '')
        c_tot_no.fill = PatternFill('solid', fgColor=total_bg)
        c_tot_no.border = total_border

        c_lbl = ws.cell(tot_row, 2, 'TOTAL')
        c_lbl.font = Font(name='Calibri', size=11, bold=True, color=navy)
        c_lbl.alignment = Alignment(horizontal='left', vertical='center')
        c_lbl.fill = PatternFill('solid', fgColor=total_bg)
        c_lbl.border = total_border

        for j in range(3, 3 + len(statuses) + 1):
            col_ltr = get_column_letter(j)
            c_sum = ws.cell(tot_row, j, f'=SUM({col_ltr}5:{col_ltr}{last_data_row})')
            c_sum.font = Font(name='Calibri', size=11, bold=True, color=navy)
            c_sum.alignment = Alignment(horizontal='center', vertical='center')
            c_sum.number_format = '#,##0'
            c_sum.fill = PatternFill('solid', fgColor=total_bg)
            c_sum.border = total_border

        c_tot_note = ws.cell(tot_row, len(headers), f'Total Personel: {len(names)}')
        c_tot_note.font = Font(name='Calibri', size=10, bold=True, color=sub_text)
        c_tot_note.alignment = Alignment(horizontal='left', vertical='center')
        c_tot_note.fill = PatternFill('solid', fgColor=total_bg)
        c_tot_note.border = total_border

        ws.auto_filter.ref = f'A4:{get_column_letter(len(headers))}{last_data_row}'

    ws.freeze_panes = 'C5'
    _auto_fit_columns(ws, min_width=10, max_width=64, padding=4)
    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = max(ws.column_dimensions['B'].width or 22, 22)
    ws.column_dimensions['J'].width = max(ws.column_dimensions['J'].width or 42, 42)

    # =========================================================
    # SHEET 2: Log Kejadian
    # =========================================================
    log = wb.create_sheet('Log Kejadian')
    lh = ['Tanggal', 'Hari', 'Nama Personel', 'Status', 'Nilai Asli', 'Sheet Sumber', 'Baris', 'File Sumber']
    log.row_dimensions[1].height = 28
    for c, h in enumerate(lh, 1):
        cell = log.cell(1, c, h)
        cell.font = Font(name='Calibri', size=11, bold=True, color=white)
        cell.fill = PatternFill('solid', fgColor=header_bg)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = header_border

    sorted_events = sorted(events, key=lambda x: (x['tanggal'], x['nama'].casefold(), x['status']))
    for i, e in enumerate(sorted_events, 2):
        log.row_dimensions[i].height = 21
        vals = [
            e['tanggal'],
            WEEKDAYS[e['tanggal'].weekday()],
            e['nama'],
            e['status'],
            e['nilai_asli'],
            e['sheet'],
            e['baris'],
            e['file'],
        ]
        row_fill = PatternFill('solid', fgColor=stripe_bg) if i % 2 == 0 else PatternFill('solid', fgColor=white)
        for c, v in enumerate(vals, 1):
            cell = log.cell(i, c, v)
            cell.font = Font(name='Calibri', size=11, color=body_text)
            cell.fill = row_fill
            cell.border = grid_border
            if c == 1:
                cell.number_format = 'dd-mm-yyyy'
                cell.alignment = Alignment(horizontal='center', vertical='center')
            elif c in (2, 4, 7):
                cell.alignment = Alignment(horizontal='center', vertical='center')
            else:
                cell.alignment = Alignment(horizontal='left', vertical='center')

        if e['status'] in status_fills:
            st_cell = log.cell(i, 4)
            st_cell.fill = status_fills[e['status']]
            st_cell.font = status_fonts[e['status']]

    if sorted_events:
        log.auto_filter.ref = f'A1:H{len(sorted_events) + 1}'

    log.freeze_panes = 'A2'
    _auto_fit_columns(log, min_width=10, max_width=45, padding=4)
    log.column_dimensions['A'].width = max(log.column_dimensions['A'].width or 15, 15)
    log.column_dimensions['B'].width = max(log.column_dimensions['B'].width or 12, 12)

    # =========================================================
    # SHEET 3: Validasi
    # =========================================================
    qc = wb.create_sheet('Validasi')
    qc.row_dimensions[1].height = 28
    qc_headers = ['Jenis Pemeriksaan', 'Jumlah', 'Keterangan']
    for c, h in enumerate(qc_headers, 1):
        cell = qc.cell(1, c, h)
        cell.font = Font(name='Calibri', size=11, bold=True, color=white)
        cell.fill = PatternFill('solid', fgColor=header_bg)
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = header_border

    summary_rows = [
        ('Kejadian Unik', len(events), 'Setelah deduplikasi tanggal-personel-status'),
        ('Duplikat', len(duplicates), 'Kejadian yang sama ditemukan lebih dari sekali'),
        ('Konflik Status', len(conflicts), 'Personel memiliki lebih dari satu status pada tanggal yang sama'),
    ]
    for idx_q, (label_q, cnt_q, desc_q) in enumerate(summary_rows, 2):
        qc.row_dimensions[idx_q].height = 21
        row_fill = PatternFill('solid', fgColor=stripe_bg) if idx_q % 2 == 0 else PatternFill('solid', fgColor=white)
        c1 = qc.cell(idx_q, 1, label_q)
        c2 = qc.cell(idx_q, 2, cnt_q)
        c3 = qc.cell(idx_q, 3, desc_q)
        c1.font = Font(name='Calibri', size=11, bold=True, color=body_text)
        c2.font = Font(name='Calibri', size=11, bold=True, color=navy)
        c3.font = Font(name='Calibri', size=11, color=body_text)
        c1.alignment = Alignment(horizontal='left', vertical='center')
        c2.alignment = Alignment(horizontal='center', vertical='center')
        c2.number_format = '#,##0'
        c3.alignment = Alignment(horizontal='left', vertical='center')
        for cc in (c1, c2, c3):
            cc.fill = row_fill
            cc.border = grid_border

    qc.row_dimensions[5].height = 10

    rr = 6
    qc.row_dimensions[rr].height = 25
    qc.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
    c_conf_hdr = qc.cell(rr, 1, 'Detail Konflik Status')
    c_conf_hdr.font = Font(name='Calibri', size=11, bold=True, color=white)
    c_conf_hdr.fill = PatternFill('solid', fgColor=header_bg)
    c_conf_hdr.alignment = Alignment(horizontal='left', vertical='center')
    for cc in range(1, 4):
        qc.cell(rr, cc).border = header_border

    rr += 1
    qc.row_dimensions[rr].height = 23
    for idx_sh, sh_title in enumerate(['Tanggal', 'Nama', 'Status Terdeteksi'], 1):
        sh_cell = qc.cell(rr, idx_sh, sh_title)
        sh_cell.font = Font(name='Calibri', size=11, bold=True, color=navy)
        sh_cell.fill = PatternFill('solid', fgColor=total_bg)
        sh_cell.alignment = Alignment(horizontal='center' if idx_sh == 1 else 'left', vertical='center')
        sh_cell.border = grid_border

    r = rr + 1
    if conflicts:
        for group in conflicts:
            qc.row_dimensions[r].height = 21
            cd = qc.cell(r, 1, group[0]['tanggal'])
            cd.number_format = 'dd-mm-yyyy'
            cd.alignment = Alignment(horizontal='center', vertical='center')
            cn = qc.cell(r, 2, group[0]['nama'])
            cn.alignment = Alignment(horizontal='left', vertical='center')
            cs = qc.cell(r, 3, ', '.join(x['status'] for x in group))
            cs.alignment = Alignment(horizontal='left', vertical='center')
            for cc in (cd, cn, cs):
                cc.font = Font(name='Calibri', size=11, color=body_text)
                cc.fill = PatternFill('solid', fgColor=white)
                cc.border = grid_border
            r += 1
    else:
        qc.row_dimensions[r].height = 21
        qc.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        c_none = qc.cell(r, 1, 'Tidak ada konflik status.')
        c_none.font = Font(name='Calibri', size=10, italic=True, color=sub_text)
        c_none.alignment = Alignment(horizontal='left', vertical='center')
        for cc in range(1, 4):
            qc.cell(r, cc).fill = PatternFill('solid', fgColor=white)
            qc.cell(r, cc).border = grid_border
        r += 1

    if issues:
        r += 1
        qc.row_dimensions[r].height = 10
        r += 1
        qc.row_dimensions[r].height = 25
        qc.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        c_iss_hdr = qc.cell(r, 1, 'Tanggal yang Perlu Diperiksa')
        c_iss_hdr.font = Font(name='Calibri', size=11, bold=True, color=white)
        c_iss_hdr.fill = PatternFill('solid', fgColor=header_bg)
        c_iss_hdr.alignment = Alignment(horizontal='left', vertical='center')
        for cc in range(1, 4):
            qc.cell(r, cc).border = header_border
        for msg in issues:
            r += 1
            qc.row_dimensions[r].height = 21
            qc.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
            c_msg = qc.cell(r, 1, msg)
            c_msg.font = Font(name='Calibri', size=11, color=body_text)
            c_msg.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            for cc in range(1, 4):
                qc.cell(r, cc).fill = PatternFill('solid', fgColor=white)
                qc.cell(r, cc).border = grid_border

    _auto_fit_columns(qc, min_width=16, max_width=72, padding=4)

    for sh in wb.worksheets:
        sh.sheet_view.showGridLines = True
        sh.sheet_properties.pageSetUpPr.fitToPage = True
        sh.page_setup.fitToWidth = 1
        sh.page_setup.fitToHeight = 0
        sh.page_setup.orientation = 'landscape'

    output = Path(output)
    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)
    return len(events), len(duplicates), len(conflicts)


def main():
    ap = argparse.ArgumentParser(description='Generator rekap piket bulanan universal')
    ap.add_argument('--input', required=True, help='File Excel sumber piket (.xlsx)')
    ap.add_argument('--month', required=True, type=int, choices=range(1, 13), help='Bulan 1-12')
    ap.add_argument('--year', required=True, type=int, help='Tahun, contoh 2026')
    ap.add_argument('--output', help='Nama file output .xlsx')
    ap.add_argument(
        '--all-days',
        action='store_true',
        help='Hitung status pada semua hari; default hanya Selasa-Sabtu sesuai aturan generator lama',
    )
    args = ap.parse_args()
    src = Path(args.input)
    if not src.exists():
        ap.error(f'File tidak ditemukan: {src}')
    if src.suffix.lower() != '.xlsx':
        ap.error('Input harus file .xlsx')
    out = args.output or f'Rekap_{MONTH_NAME[args.month]}_{args.year}.xlsx'
    try:
        regular_days = None if args.all_days else {'selasa', 'rabu', 'kamis', 'jumat', 'sabtu'}
        events, dates, issues, staff = read_workbook(src, args.month, args.year, regular_days)
        n, d, c = build_report(events, args.month, args.year, out, src, issues, staff)
    except Exception as exc:
        print(f'GAGAL: {exc}', file=sys.stderr)
        return 2
    hari_label = 'Semua hari' if args.all_days else 'Selasa-Sabtu (aturan standar)'
    print(
        f'Selesai: {out}\n'
        f'Bulan: {MONTH_NAME[args.month]} {args.year}\n'
        f'Filter hari: {hari_label}\n'
        f'Personel terdeteksi: {len(staff)}\n'
        f'Kejadian unik: {n}\n'
        f'Duplikat diabaikan: {d}\n'
        f'Konflik perlu diperiksa: {c}'
    )
    if not events:
        print('PERINGATAN: tidak ada status terdeteksi. Periksa format tanggal, sheet, dan kata status.')
    if issues:
        print('Tanggal yang perlu diperiksa:')
        [print(' - ' + x) for x in issues]
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
