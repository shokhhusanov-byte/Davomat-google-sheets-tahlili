import sys
sys.path.insert(0, '.')
from parse_common import col_letters_to_num, num_to_col_letters
from analyze import detect_columns, detect_date_start, get_meta_texts, extract_teacher_and_course, status_of, norm
from dateparse import resolve_dates

def process_sheet(sheet_name, day_type, rowmap):
    """
    rowmap: {row_num: {col_letter: value}}
    Returns dict with: header_row, ism_col, familya_col, raqam_col, date_cols (list of col letters),
    resolved_dates (list of date or None aligned with date_cols), teacher, course_extra,
    students: list of dicts with chunk_index, row_num, ism, familya, raqam, statuses (dict date->status)
    or an 'error' key if columns couldn't be detected.
    """
    result = {'sheet_name': sheet_name}
    header_row, ism_col, familya_col, raqam_col, method = detect_columns(rowmap)
    result['detect_method'] = method
    if header_row is None or ism_col is None or familya_col is None or raqam_col is None:
        result['error'] = f"Ustunlarni aniqlab bo'lmadi (method={method})"
        return result

    result['header_row'] = header_row
    result['ism_col'] = ism_col
    result['familya_col'] = familya_col
    result['raqam_col'] = raqam_col

    date_start_col = detect_date_start(rowmap, header_row, raqam_col)
    if date_start_col is None:
        result['date_cols'] = []
        result['resolved_dates'] = []
    else:
        header_row_data = rowmap.get(header_row, {})
        max_col_num = max((col_letters_to_num(c) for c in header_row_data.keys()), default=col_letters_to_num(date_start_col))
        date_cols = []
        start_num = col_letters_to_num(date_start_col)
        for cn in range(start_num, max_col_num + 1):
            date_cols.append(num_to_col_letters(cn))
        raw_vals = [header_row_data.get(c) for c in date_cols]
        resolved, tags = resolve_dates(raw_vals, day_type)
        result['date_cols'] = date_cols
        result['resolved_dates'] = resolved
        result['date_tags'] = tags

    meta_texts = get_meta_texts(rowmap, header_row, ism_col)
    teacher, course_extra = extract_teacher_and_course(meta_texts)
    result['teacher'] = teacher
    result['course_extra'] = course_extra

    # Now walk rows after header_row to max row, grouping into chunks separated by
    # 2+ consecutive fully-empty rows (no Ism AND no Familya)
    rows_sorted = sorted(k for k in rowmap.keys() if k > header_row)
    if not rows_sorted:
        result['chunks'] = []
        return result
    max_row = rows_sorted[-1]

    def is_student_row(rn):
        row = rowmap.get(rn, {})
        ism_v = norm(row.get(ism_col))
        fam_v = norm(row.get(familya_col))
        return bool(ism_v) and bool(fam_v)

    chunks = []
    current_chunk = []
    blank_streak = 0
    rn = header_row + 1
    while rn <= max_row:
        if is_student_row(rn):
            current_chunk.append(rn)
            blank_streak = 0
        else:
            blank_streak += 1
            if blank_streak >= 2 and current_chunk:
                chunks.append(current_chunk)
                current_chunk = []
        rn += 1
    if current_chunk:
        chunks.append(current_chunk)

    result['chunks_raw'] = chunks
    return result
