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
from openpyxl.worksheet.table import Table, TableStyleInfo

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

    navy = '1E293B'
    slate_sub = 'F8FAFC'
    stripe = 'F1F5F9'
    total_fill = 'E2E8F0'
    white = 'FFFFFF'
    border_color = 'CBD5E1'

    thin_side = Side(style='thin', color=border_color)
    med_navy = Side(style='medium', color=navy)
    double_bottom = Side(style='double', color=navy)

    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_border = Border(left=thin_side, right=thin_side, top=med_navy, bottom=med_navy)
    total_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=double_bottom)

    status_fills = {
        'SAKIT': PatternFill('solid', fgColor='FEE2E2'),
        'CUTI': PatternFill('solid', fgColor='DBEAFE'),
        'CUTI HAID': PatternFill('solid', fgColor='FCE7F3'),
        'TRAINING': PatternFill('solid', fgColor='FEF3C7'),
        'KULIAH': PatternFill('solid', fgColor='E0E7FF'),
        'ASMIOTA': PatternFill('solid', fgColor='DCFCE7'),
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
    ws.row_dimensions[1].height = 32

    ws.merge_cells('A2:J2')
    ws['A2'] = (
        f"Sumber: {Path(input_path).name}  |  "
        f"Kejadian unik: {len(events)}  |  "
        f"Duplikat diabaikan: {len(duplicates)}  |  "
        f"Konflik status: {len(conflicts)}"
    )
    ws['A2'].font = Font(name='Calibri', size=10, italic=True, color='334155')
    ws['A2'].fill = PatternFill('solid', fgColor=slate_sub)
    ws['A2'].alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    ws.row_dimensions[2].height = 22
    ws.row_dimensions[3].height = 10

    headers = ['No', 'Nama Personel'] + statuses + ['Total', 'Rincian Tanggal']
    ws.row_dimensions[4].height = 26
    for c, h in enumerate(headers, 1):
        cell = ws.cell(4, c, h)
        cell.font = Font(name='Calibri', size=11, bold=True, color=white)
        cell.fill = PatternFill('solid', fgColor=navy)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = header_border

    names = sorted(
        set(all_staff or []) | set(counts) | set(e['nama'] for e in events),
        key=str.casefold,
    )

    for idx, name in enumerate(names, 1):
        r = 4 + idx
        row_fill = PatternFill('solid', fgColor=stripe) if idx % 2 == 0 else PatternFill('solid', fgColor=white)

        c_no = ws.cell(r, 1, idx)
        c_no.alignment = Alignment(horizontal='center', vertical='top')
        c_no.number_format = '0'

        c_name = ws.cell(r, 2, name)
        c_name.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)
        c_name.font = Font(name='Calibri', size=11, bold=True, color='0F172A')

        for j, st in enumerate(statuses, 3):
            val_cnt = counts[name][st]
            c_st = ws.cell(r, j, val_cnt)
            c_st.alignment = Alignment(horizontal='center', vertical='top')
            c_st.number_format = '#,##0;-#,##0;"-"'
            if val_cnt > 0 and st in status_fills:
                c_st.fill = status_fills[st]
                c_st.font = Font(name='Calibri', size=11, bold=True, color='0F172A')

        total_col = 3 + len(statuses)
        c_tot = ws.cell(r, total_col, f'=SUM(C{r}:H{r})')
        c_tot.alignment = Alignment(horizontal='center', vertical='top')
        c_tot.number_format = '#,##0'
        c_tot.font = Font(name='Calibri', size=11, bold=True, color='0F172A')

        ds = sorted(details[name], key=lambda x: (x['tanggal'], x['status']))
        detail_text = '; '.join(f"{e['status']} ({e['tanggal'].strftime('%d-%m-%Y')})" for e in ds)
        c_det = ws.cell(r, total_col + 1, detail_text if detail_text else '-')
        c_det.alignment = Alignment(horizontal='left', vertical='top', wrap_text=True)

        for c in range(1, len(headers) + 1):
            cell = ws.cell(r, c)
            if cell.font == Font():
                cell.font = Font(name='Calibri', size=11, color='1E293B')
            if c not in range(3, 3 + len(statuses)) or counts[name][statuses[c - 3]] == 0:
                cell.fill = row_fill
            cell.border = grid_border

        est_lines = max(1, (len(detail_text) // 75) + detail_text.count(';') // 4 + 1)
        ws.row_dimensions[r].height = max(22, est_lines * 16 + 4)

    last_data_row = 4 + len(names)
    if names:
        tot_row = last_data_row + 1
        ws.row_dimensions[tot_row].height = 24
        ws.cell(tot_row, 1, '').border = total_border
        c_lbl = ws.cell(tot_row, 2, 'TOTAL')
        c_lbl.font = Font(name='Calibri', size=11, bold=True, color=navy)
        c_lbl.alignment = Alignment(horizontal='left', vertical='center')
        c_lbl.border = total_border
        c_lbl.fill = PatternFill('solid', fgColor=total_fill)
        ws.cell(tot_row, 1).fill = PatternFill('solid', fgColor=total_fill)

        for j in range(3, 3 + len(statuses) + 1):
            col_ltr = get_column_letter(j)
            c_sum = ws.cell(tot_row, j, f'=SUM({col_ltr}5:{col_ltr}{last_data_row})')
            c_sum.font = Font(name='Calibri', size=11, bold=True, color=navy)
            c_sum.alignment = Alignment(horizontal='center', vertical='center')
            c_sum.number_format = '#,##0'
            c_sum.fill = PatternFill('solid', fgColor=total_fill)
            c_sum.border = total_border

        c_tot_note = ws.cell(tot_row, len(headers), f'Total personel: {len(names)}')
        c_tot_note.font = Font(name='Calibri', size=10, italic=True, color='334155')
        c_tot_note.alignment = Alignment(horizontal='left', vertical='center')
        c_tot_note.fill = PatternFill('solid', fgColor=total_fill)
        c_tot_note.border = total_border

        ref = f'A4:{get_column_letter(len(headers))}{last_data_row}'
        tab = Table(displayName='TabelRekap', ref=ref)
        tab.tableStyleInfo = TableStyleInfo(
            name='TableStyleMedium2',
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=False,
            showColumnStripes=False,
        )
        ws.add_table(tab)
        ws.auto_filter.ref = ref

    ws.freeze_panes = 'C5'
    _auto_fit_columns(ws, min_width=10, max_width=78, padding=4)
    ws.column_dimensions['A'].width = 6
    ws.column_dimensions['B'].width = max(ws.column_dimensions['B'].width or 24, 24)
    ws.column_dimensions['J'].width = max(ws.column_dimensions['J'].width or 45, 48)

    # =========================================================
    # SHEET 2: Log Kejadian
    # =========================================================
    log = wb.create_sheet('Log Kejadian')
    lh = ['Tanggal', 'Hari', 'Nama Personel', 'Status', 'Nilai Asli', 'Sheet Sumber', 'Baris', 'File Sumber']
    log.row_dimensions[1].height = 25
    for c, h in enumerate(lh, 1):
        cell = log.cell(1, c, h)
        cell.font = Font(name='Calibri', size=11, bold=True, color=white)
        cell.fill = PatternFill('solid', fgColor=navy)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = header_border

    sorted_events = sorted(events, key=lambda x: (x['tanggal'], x['nama'].casefold(), x['status']))
    for i, e in enumerate(sorted_events, 2):
        log.row_dimensions[i].height = 20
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
        row_fill = PatternFill('solid', fgColor=stripe) if i % 2 == 0 else PatternFill('solid', fgColor=white)
        for c, v in enumerate(vals, 1):
            cell = log.cell(i, c, v)
            cell.font = Font(name='Calibri', size=11, color='1E293B')
            cell.fill = row_fill
            cell.border = grid_border
            if c == 1:
                cell.number_format = 'dd mmmm yyyy'
                cell.alignment = Alignment(horizontal='left', vertical='center')
            elif c in (2, 4, 7):
                cell.alignment = Alignment(horizontal='center', vertical='center')
            else:
                cell.alignment = Alignment(horizontal='left', vertical='center')

        if e['status'] in status_fills:
            st_cell = log.cell(i, 4)
            st_cell.fill = status_fills[e['status']]
            st_cell.font = Font(name='Calibri', size=11, bold=True, color='0F172A')

    if sorted_events:
        tab_log = Table(displayName='TabelLog', ref=f'A1:H{len(sorted_events) + 1}')
        tab_log.tableStyleInfo = TableStyleInfo(
            name='TableStyleMedium2',
            showFirstColumn=False,
            showLastColumn=False,
            showRowStripes=False,
            showColumnStripes=False,
        )
        log.add_table(tab_log)

    log.freeze_panes = 'A2'
    _auto_fit_columns(log, min_width=10, max_width=45, padding=4)
    log.column_dimensions['A'].width = max(log.column_dimensions['A'].width or 18, 20)

    # =========================================================
    # SHEET 3: Validasi
    # =========================================================
    qc = wb.create_sheet('Validasi')
    qc.row_dimensions[1].height = 25
    qc_headers = ['Jenis Pemeriksaan', 'Jumlah', 'Keterangan']
    for c, h in enumerate(qc_headers, 1):
        cell = qc.cell(1, c, h)
        cell.font = Font(name='Calibri', size=11, bold=True, color=white)
        cell.fill = PatternFill('solid', fgColor=navy)
        cell.alignment = Alignment(horizontal='center', vertical='center')
        cell.border = header_border

    summary_rows = [
        ('Kejadian unik', len(events), 'Setelah deduplikasi tanggal-personel-status'),
        ('Duplikat', len(duplicates), 'Kejadian yang sama ditemukan lebih dari sekali'),
        ('Konflik status', len(conflicts), 'Personel memiliki lebih dari satu status pada tanggal yang sama'),
    ]
    for idx_q, (label_q, cnt_q, desc_q) in enumerate(summary_rows, 2):
        qc.row_dimensions[idx_q].height = 20
        c1 = qc.cell(idx_q, 1, label_q)
        c2 = qc.cell(idx_q, 2, cnt_q)
        c3 = qc.cell(idx_q, 3, desc_q)
        c1.font = Font(name='Calibri', size=11, bold=True, color='0F172A')
        c2.font = Font(name='Calibri', size=11, bold=True, color='0F172A')
        c3.font = Font(name='Calibri', size=11, color='1E293B')
        c1.alignment = Alignment(horizontal='left', vertical='center')
        c2.alignment = Alignment(horizontal='center', vertical='center')
        c3.alignment = Alignment(horizontal='left', vertical='center')
        for cc in (c1, c2, c3):
            cc.border = grid_border

    rr = 6
    qc.row_dimensions[rr].height = 24
    qc.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=3)
    c_conf_hdr = qc.cell(rr, 1, 'Detail Konflik Status')
    c_conf_hdr.font = Font(name='Calibri', size=11, bold=True, color=white)
    c_conf_hdr.fill = PatternFill('solid', fgColor=navy)
    c_conf_hdr.alignment = Alignment(horizontal='left', vertical='center')
    for cc in range(1, 4):
        qc.cell(rr, cc).border = header_border

    rr += 1
    qc.row_dimensions[rr].height = 22
    for idx_sh, sh_title in enumerate(['Tanggal', 'Nama', 'Status terdeteksi'], 1):
        sh_cell = qc.cell(rr, idx_sh, sh_title)
        sh_cell.font = Font(name='Calibri', size=11, bold=True, color='0F172A')
        sh_cell.fill = PatternFill('solid', fgColor=total_fill)
        sh_cell.alignment = Alignment(horizontal='center' if idx_sh == 1 else 'left', vertical='center')
        sh_cell.border = grid_border

    r = rr + 1
    if conflicts:
        for group in conflicts:
            qc.row_dimensions[r].height = 20
            cd = qc.cell(r, 1, group[0]['tanggal'])
            cd.number_format = 'dd-mm-yyyy'
            cd.alignment = Alignment(horizontal='center', vertical='center')
            cn = qc.cell(r, 2, group[0]['nama'])
            cn.alignment = Alignment(horizontal='left', vertical='center')
            cs = qc.cell(r, 3, ', '.join(x['status'] for x in group))
            cs.alignment = Alignment(horizontal='left', vertical='center')
            for cc in (cd, cn, cs):
                cc.font = Font(name='Calibri', size=11, color='1E293B')
                cc.border = grid_border
            r += 1
    else:
        qc.row_dimensions[r].height = 20
        qc.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        c_none = qc.cell(r, 1, 'Tidak ada konflik status.')
        c_none.font = Font(name='Calibri', size=10, italic=True, color='475569')
        c_none.alignment = Alignment(horizontal='left', vertical='center')
        for cc in range(1, 4):
            qc.cell(r, cc).border = grid_border
        r += 1

    if issues:
        r += 1
        qc.row_dimensions[r].height = 24
        qc.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        c_iss_hdr = qc.cell(r, 1, 'Tanggal yang Perlu Diperiksa')
        c_iss_hdr.font = Font(name='Calibri', size=11, bold=True, color=white)
        c_iss_hdr.fill = PatternFill('solid', fgColor=navy)
        c_iss_hdr.alignment = Alignment(horizontal='left', vertical='center')
        for cc in range(1, 4):
            qc.cell(r, cc).border = header_border
        for msg in issues:
            r += 1
            qc.row_dimensions[r].height = 20
            qc.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
            c_msg = qc.cell(r, 1, msg)
            c_msg.font = Font(name='Calibri', size=11, color='1E293B')
            c_msg.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
            for cc in range(1, 4):
                qc.cell(r, cc).border = grid_border

    _auto_fit_columns(qc, min_width=16, max_width=75, padding=4)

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
