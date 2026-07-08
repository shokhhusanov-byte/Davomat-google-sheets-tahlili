import sys, re, json
from datetime import date
sys.path.insert(0, '.')
from parse_common import Workbook, col_letters_to_num, num_to_col_letters
from dateparse import resolve_dates, candidates_for_raw

PHONE_RE = re.compile(r'\d')

def is_phoneish(v):
    if v is None:
        return False
    s = str(v)
    digits = sum(1 for ch in s if ch.isdigit())
    return digits >= 6

def norm(s):
    if s is None:
        return ''
    return str(s).strip()


def norm_phone(s):
    """Some phone numbers got mangled into scientific-notation floats by Excel/Sheets
    (e.g. '9.46524214E8' instead of '946524214'). Detect and expand those back to
    plain digit strings; otherwise return the value normalized as usual."""
    v = norm(s)
    if not v:
        return v
    if re.match(r'^-?\d+(\.\d+)?[eE][+-]?\d+$', v):
        try:
            f = float(v)
            if f == int(f):
                return str(int(f))
        except ValueError:
            pass
    return v

def status_of(raw):
    if raw is None:
        return 'EMPTY'
    s = str(raw).strip()
    if s == '':
        return 'EMPTY'
    sl = s.lower()
    if sl.startswith('yes'):
        return 'YES'
    if sl.startswith('late'):
        return 'LATE'
    if sl.startswith('no'):
        return 'NO'
    if sl.startswith('keladi'):
        return 'YES'
    if sl.startswith('kelmaydi'):
        return 'NO'
    if sl.startswith("ko'tarmadi") or sl.startswith('kotarmadi'):
        return 'OTHER'
    return 'OTHER'

def detect_columns(rowmap, max_row_search=8):
    """Detect header_row, ism_col, familya_col, raqam_col (as column letters)."""
    rows_sorted = sorted(rowmap.keys())
    header_row = None
    ism_col = None
    familya_col = None
    raqam_col = None

    # Attempt 1: find 'ism' literal
    for rn in rows_sorted:
        if rn > max_row_search + 4:
            break
        row = rowmap[rn]
        for col, val in row.items():
            if norm(val).lower() == 'ism':
                header_row = rn
                ism_col = col
                break
        if header_row:
            break

    if header_row:
        row = rowmap[header_row]
        for col, val in row.items():
            vl = norm(val).lower()
            if vl.startswith('famil'):
                familya_col = col
            if vl == 'raqam':
                raqam_col = col
        if familya_col is None:
            familya_col = num_to_col_letters(col_letters_to_num(ism_col) + 1)
        if raqam_col is None:
            raqam_col = num_to_col_letters(col_letters_to_num(familya_col) + 1)
        return header_row, ism_col, familya_col, raqam_col, 'ism_label'

    # Attempt 2 (fallback): guess header row = row with most date-like values among rows 1..10
    best_row = None
    best_count = -1
    for rn in rows_sorted:
        if rn > 10:
            break
        row = rowmap[rn]
        cnt = 0
        for col, val in row.items():
            if candidates_for_raw(val):
                cnt += 1
        if cnt > best_count:
            best_count = cnt
            best_row = rn
    header_row = best_row

    # find raqam_col: scan rows header_row+1 .. header_row+15 for phone-ish value in columns
    # with column-number <= 10 (A..J) as an early-column heuristic
    raqam_col = None
    for rn in rows_sorted:
        if rn <= header_row or rn > header_row + 15:
            continue
        row = rowmap[rn]
        for col, val in sorted(row.items(), key=lambda kv: col_letters_to_num(kv[0])):
            if col_letters_to_num(col) > 10:
                continue
            if is_phoneish(val) and not candidates_for_raw(val):
                raqam_col = col
                break
        if raqam_col:
            break

    if raqam_col is None:
        return header_row, None, None, None, 'failed'

    rn_num = col_letters_to_num(raqam_col)
    ism_col = num_to_col_letters(rn_num - 2) if rn_num > 2 else None
    familya_col = num_to_col_letters(rn_num - 1) if rn_num > 1 else None
    return header_row, ism_col, familya_col, raqam_col, 'phone_fallback'


def detect_date_start(rowmap, header_row, raqam_col):
    row = rowmap.get(header_row, {})
    raqam_num = col_letters_to_num(raqam_col)
    cols_sorted = sorted(row.keys(), key=col_letters_to_num)
    date_start_col = None
    for col in cols_sorted:
        cn = col_letters_to_num(col)
        if cn <= raqam_num:
            continue
        val = row[col]
        if candidates_for_raw(val):
            date_start_col = col
            break
    return date_start_col


def get_meta_texts(rowmap, header_row, ism_col):
    """Collect free-text metadata values from rows 1..header_row, columns A and B,
    excluding header labels and obvious day-type/group markers."""
    texts = []
    for rn in range(1, header_row + 1):
        row = rowmap.get(rn, {})
        for col in ('A', 'B'):
            if col == ism_col:
                continue
            val = row.get(col)
            if val is None:
                continue
            s = norm(val)
            if s == '':
                continue
            sl = s.lower()
            if sl in ('ism', 'familya', 'familiya', 'raqam'):
                continue
            if candidates_for_raw(val):
                continue
            # skip pure numeric (like time fractions 0.395833)
            try:
                float(s)
                continue
            except ValueError:
                pass
            texts.append(s)
    return texts


def extract_teacher_and_course(meta_texts):
    filtered = []
    for t in meta_texts:
        tl = t.lower()
        if 'toq' in tl or 'juft' in tl:
            continue
        if 'group' in tl or '✅' in t:
            continue
        filtered.append(t)
    teacher = filtered[-1] if filtered else None
    course_extra = filtered[:-1] if filtered else []
    return teacher, course_extra
