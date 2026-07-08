import sys
sys.path.insert(0, '.')
from analyze import status_of, norm, norm_phone

def compute_student_record(row, ism_col, familya_col, raqam_col, date_cols, resolved_dates):
    """
    row: {col_letter: value} for a single student row
    Returns dict with ism, familya, raqam, joined_date, last_attended_date,
    only_no (bool), trailing_no_count (int after last real attendance),
    max_consecutive_yes_late_from_start (int, for "sinov darsiga kelgan" detection),
    total_yes_late (int), statuses_in_order: list of (date_or_None, status)
    """
    ism = norm(row.get(ism_col))
    familya = norm(row.get(familya_col))
    raqam = norm_phone(row.get(raqam_col))

    statuses_in_order = []
    for col, d in zip(date_cols, resolved_dates):
        raw = row.get(col)
        st = status_of(raw)
        if st == 'EMPTY':
            continue
        statuses_in_order.append((d, st))

    joined_date = None
    for d, st in statuses_in_order:
        if d is not None:
            joined_date = d
            break

    last_attended_date = None
    last_attended_idx = None
    for idx, (d, st) in enumerate(statuses_in_order):
        if st in ('YES', 'LATE') and d is not None:
            last_attended_date = d
            last_attended_idx = idx

    only_no = last_attended_date is None and any(st == 'NO' for d, st in statuses_in_order)
    has_any_marks = len(statuses_in_order) > 0

    trailing_no_count = 0
    trailing_no_last_date = None
    if last_attended_idx is not None:
        for d, st in statuses_in_order[last_attended_idx + 1:]:
            if st == 'NO':
                trailing_no_count += 1
                if d is not None:
                    trailing_no_last_date = d
            # ignore OTHER/etc. in count but keep scanning
    elif only_no:
        # count all No's for reference (student never attended)
        for d, st in statuses_in_order:
            if st == 'NO':
                trailing_no_count += 1
                if d is not None:
                    trailing_no_last_date = d

    total_yes_late = sum(1 for d, st in statuses_in_order if st in ('YES', 'LATE'))

    return {
        'ism': ism,
        'familya': familya,
        'raqam': raqam,
        'joined_date': joined_date,
        'last_attended_date': last_attended_date,
        'only_no': only_no,
        'has_any_marks': has_any_marks,
        'trailing_no_count': trailing_no_count,
        'trailing_no_last_date': trailing_no_last_date,
        'total_yes_late': total_yes_late,
    }


def build_comment(rec):
    parts = []
    if rec['only_no']:
        parts.append("Faqat 'Yo'q' deb belgilangan, birorta ham haqiqiy kelgan kuni yo'q")
    if rec['trailing_no_count'] > 0 and not rec['only_no']:
        last_str = rec['trailing_no_last_date'].strftime('%Y-%m-%d') if rec['trailing_no_last_date'] else "?"
        parts.append(f"oxirgi kelganidan keyin yana {rec['trailing_no_count']} marta ketma-ket Yo'q belgilangan, {last_str}gacha")
    return "; ".join(parts)
