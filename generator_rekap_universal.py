#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Generator Rekap Piket Pamulang Universal.

Membaca workbook piket XLSX secara langsung. Setiap sheet dapat berisi satu
siklus tanggal (mis. 26 bulan sebelumnya s.d. 25 bulan berjalan).
Dependensi: openpyxl (pip install openpyxl)
"""
from datetime import date, datetime, timedelta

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

    # Jika ada tahun eksplisit di dalam string tanggal, pakai sebagai acuan utama;
    # jika tidak ada, pakai context_year (jika ada) lalu target_year.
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
            # Abaikan angka serial tanggal Excel murni agar tidak tertukar dengan tahun
            if re.fullmatch(r'\d{5}(?:\.\d+)?', s):
                continue
            for m4 in YEAR_4_RE.findall(s):
                counts_4[int(m4)] += 1
            for m2 in YEAR_2_RE.findall(s):
                y2 = _norm_2digit_year(m2)
                if 2020 <= y2 <= 2035:
                    counts_2[y2] += 1

    if counts_4:
        # Jika target_year muncul, utamakan jika jumlahnya dominan; jika tidak, ambil tahun terbanyak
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
