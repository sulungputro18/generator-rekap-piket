#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generator Rekap Piket Pamulang Universal.

Membaca workbook piket XLSX secara langsung. Setiap sheet dapat berisi satu
siklus tanggal (mis. 26 bulan sebelumnya s.d. 25 bulan berjalan).
Dependensi: openpyxl (pip install openpyxl)
"""
from __future__ import annotations
import argparse, calendar, re, sys
from collections import defaultdict
from datetime import date, datetime, timedelta
from pathlib import Path
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

MONTHS = {
    'januari': 1, 'jan': 1, 'februari': 2, 'feb': 2, 'maret': 3, 'mar': 3, 'april': 4, 'apr': 4,
    'mei': 5, 'juni': 6, 'jun': 6, 'juli': 7, 'jul': 7, 'agustus': 8, 'agu': 8, 'ags': 8, 'agt': 8, 'agutus': 8,
    'september': 9, 'sep': 9, 'sept': 9, 'oktober': 10, 'okt': 10, 'november': 11, 'nov': 11,
    'desember': 12, 'des': 12
}
MONTH_NAME = ['', 'Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember']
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
        date_col = next((i + 1 for i, h in enumerate(headers) if norm(h) in ('tgl', 'tanggal', 'hari/tanggal', 'hari / tanggal')), 1)
        reserved = {'total', 'ket', 'keterangan', 'jumlah', 'hari', 'tanggal', 'tgl'}
        staff_cols = [(i + 1, str(h).strip()) for i, h in enumerate(headers) if i + 1 != date_col and h is not None and str(h).strip() and norm(h) not in reserved]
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
    ws = wb.active
    ws.title = 'Rekap Bulanan'
    navy = '1F2937'
    white = 'FFFFFF'
    thin = Side(style='thin', color='CBD5E1')

    ws.merge_cells('A1:J1')
    ws['A1'] = f'REKAP PIKET PAMULANG — {MONTH_NAME[month].upper()} {year}'
    ws['A1'].font = Font(name='Calibri', size=16, bold=True, color=white)
    ws['A1'].fill = PatternFill('solid', fgColor=navy)
    ws['A1'].alignment = Alignment(horizontal='center')
    ws.row_dimensions[1].height = 30

    ws.merge_cells('A2:J2')
    ws['A2'] = f'Sumber: {Path(input_path).name} | Kejadian unik: {len(events)} | Duplikat diabaikan: {len(duplicates)} | Konflik status: {len(conflicts)}'
    ws['A2'].font = Font(italic=True, color='475569')
    ws['A2'].alignment = Alignment(wrap_text=True)

    headers = ['No', 'Nama Personel'] + statuses + ['Total', 'Rincian Tanggal']
    for c, h in enumerate(headers, 1):
        x = ws.cell(4, c, h)
        x.font = Font(bold=True, color=white)
        x.fill = PatternFill('solid', fgColor=navy)
        x.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        x.border = Border(bottom=thin)

    names = sorted(set(all_staff or []) | set(counts) | set(e['nama'] for e in events), key=str.casefold)
    for idx, name in enumerate(names, 1):
        r = 4 + idx
        ws.cell(r, 1, idx)
        ws.cell(r, 2, name)
        for j, status in enumerate(statuses, 3):
            ws.cell(r, j, counts[name][status])
        total_col = 3 + len(statuses)
        ws.cell(r, total_col, f'=SUM(C{r}:H{r})')
        ds = sorted(details[name], key=lambda x: (x['tanggal'], x['status']))
        text = '; '.join(f"{e['status']}: {e['tanggal'].strftime('%d-%m-%Y')}" for e in ds)
        ws.cell(r, total_col + 1, text)
        for c in range(1, len(headers) + 1):
            cell = ws.cell(r, c)
            cell.border = Border(bottom=thin)
            cell.alignment = Alignment(vertical='top', wrap_text=(c == len(headers)))
            if idx % 2 == 0:
                cell.fill = PatternFill('solid', fgColor='F1F5F9')

    last = 4 + len(names)
    if names:
        ref = f'A4:{get_column_letter(len(headers))}{last}'
        tab = Table(displayName='TabelRekap', ref=ref)
        tab.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True, showColumnStripes=False)
        ws.add_table(tab)

    ws.freeze_panes = 'C5'
    ws.auto_filter.ref = f'A4:{get_column_letter(len(headers))}{max(last, 4)}'
    widths = {1: 7, 2: 30, **{i: 14 for i in range(3, 9)}, 9: 12, 10: 80}
    for c, w in widths.items():
        ws.column_dimensions[get_column_letter(c)].width = w

    # Log detail
    log = wb.create_sheet('Log Kejadian')
    lh = ['Tanggal', 'Hari', 'Nama Personel', 'Status', 'Nilai Asli', 'Sheet Sumber', 'Baris', 'File Sumber']
    for c, h in enumerate(lh, 1):
        x = log.cell(1, c, h)
        x.font = Font(bold=True, color=white)
        x.fill = PatternFill('solid', fgColor=navy)
        x.alignment = Alignment(horizontal='center', wrap_text=True)
    for i, e in enumerate(sorted(events, key=lambda x: (x['tanggal'], x['nama'].casefold(), x['status'])), 2):
        vals = [e['tanggal'], WEEKDAYS[e['tanggal'].weekday()], e['nama'], e['status'], e['nilai_asli'], e['sheet'], e['baris'], e['file']]
        for c, v in enumerate(vals, 1):
            log.cell(i, c, v).border = Border(bottom=thin)
        log.cell(i, 1).number_format = 'dd mmmm yyyy'
    if events:
        tab = Table(displayName='TabelLog', ref=f'A1:H{len(events) + 1}')
        tab.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
        log.add_table(tab)
    for c, w in enumerate([18, 14, 28, 16, 24, 24, 10, 32], 1):
        log.column_dimensions[get_column_letter(c)].width = w
    log.freeze_panes = 'A2'

    # Sheet kontrol kualitas
    qc = wb.create_sheet('Validasi')
    qc.append(['Jenis Pemeriksaan', 'Jumlah', 'Keterangan'])
    qc.append(['Kejadian unik', len(events), 'Setelah deduplikasi tanggal-personel-status'])
    qc.append(['Duplikat', len(duplicates), 'Kejadian yang sama ditemukan lebih dari sekali'])
    qc.append(['Konflik status', len(conflicts), 'Personel memiliki lebih dari satu status pada tanggal yang sama'])
    for row in qc.iter_rows(min_row=1, max_row=4, min_col=1, max_col=3):
        for cell in row:
            cell.border = Border(bottom=thin)
    for cell in qc[1]:
        cell.font = Font(bold=True, color=white)
        cell.fill = PatternFill('solid', fgColor=navy)
    rr = 6
    qc.cell(rr, 1, 'Detail Konflik')
    for cell in qc[rr]:
        cell.font = Font(bold=True, color=white)
        cell.fill = PatternFill('solid', fgColor=navy)
    qc.cell(rr + 1, 1, 'Tanggal')
    qc.cell(rr + 1, 2, 'Nama')
    qc.cell(rr + 1, 3, 'Status terdeteksi')
    for cell in qc[rr + 1]:
        cell.font = Font(bold=True)
    r = rr + 2
    for group in conflicts:
        qc.cell(r, 1, group[0]['tanggal'])
        qc.cell(r, 1).number_format = 'dd-mm-yyyy'
        qc.cell(r, 2, group[0]['nama'])
        qc.cell(r, 3, ', '.join(x['status'] for x in group))
        r += 1
    if issues:
        r += 1
        qc.cell(r, 1, 'Tanggal yang perlu diperiksa')
        for msg in issues:
            r += 1
            qc.cell(r, 1, msg)
    for c, w in enumerate([28, 32, 70], 1):
        qc.column_dimensions[get_column_letter(c)].width = w

    for sh in wb.worksheets:
        sh.sheet_view.showGridLines = False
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
    ap.add_argument('--all-days', action='store_true', help='Hitung status pada semua hari; default hanya Selasa-Sabtu sesuai aturan generator lama')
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
    print(f'Selesai: {out}\nBulan: {MONTH_NAME[args.month]} {args.year}\nFilter hari: {hari_label}\nPersonel terdeteksi: {len(staff)}\nKejadian unik: {n}\nDuplikat diabaikan: {d}\nKonflik perlu diperiksa: {c}')
    if not events:
        print('PERINGATAN: tidak ada status terdeteksi. Periksa format tanggal, sheet, dan kata status.')
    if issues:
        print('Tanggal yang perlu diperiksa:')
        [print(' - ' + x) for x in issues]
    return 0

if __name__ == '__main__':
    raise SystemExit(main())
