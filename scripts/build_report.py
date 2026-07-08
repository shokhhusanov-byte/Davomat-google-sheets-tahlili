import sys, json
sys.path.insert(0, '.')
from parse_common import Workbook
from process_sheet import process_sheet
from analyze import status_of, norm
from student_calc import compute_student_record, build_comment

FILE_PATH = '../Toq Davomat 2025.xlsx'
DAY_TYPE = 'toq'   # Toq = Dush/Chor/Juma
BRANCH = 'Bulvar'

def is_group_like_sheet(sheet_name, rowmap):
    """Heuristic: does this sheet look like a group-attendance sheet (has Ism/Familya-ish
    columns detectable)? We rely on process_sheet's own detection and error field."""
    return True  # decided later based on process_sheet result


def main():
    wb = Workbook(FILE_PATH)

    closed_groups = []       # hidden sheets
    excluded_sheets = []     # visible but not a normal group sheet
    active_records = []      # list of dicts (final row data)
    left_records = []

    for s in wb.sheets:
        name = s['name']
        if s['state'] != 'visible':
            closed_groups.append(name)
            continue

        rowmap = dict(wb.parse_sheet_rows(s['target']))
        res = process_sheet(name, DAY_TYPE, rowmap)

        if res.get('error'):
            excluded_sheets.append({'name': name, 'reason': res['error']})
            continue

        header_row = res['header_row']
        ism_col = res['ism_col']
        familya_col = res['familya_col']
        raqam_col = res['raqam_col']
        date_cols = res.get('date_cols', [])
        resolved_dates = res.get('resolved_dates', [])
        teacher = res.get('teacher')
        chunks_raw = res.get('chunks_raw', [])

        if not chunks_raw:
            excluded_sheets.append({'name': name, 'reason': 'Talaba qatorlari topilmadi (bosh guruh yoki format mos kelmadi)'})
            continue

        # Build per-student records per chunk, tagging chunk index
        chunk_students = []  # list of list of (row_num, record)
        for chunk_idx, row_nums in enumerate(chunks_raw):
            recs = []
            for rn in row_nums:
                row = rowmap.get(rn, {})
                rec = compute_student_record(row, ism_col, familya_col, raqam_col, date_cols, resolved_dates)
                recs.append((rn, rec))
            chunk_students.append(recs)

        active_chunk = chunk_students[0] if chunk_students else []
        left_chunks = chunk_students[1:] if len(chunk_students) > 1 else []

        # Build active key set (ism+familya, case-insensitive) for dedupe/dominance
        def key_of(rec):
            return (rec['ism'].strip().lower(), rec['familya'].strip().lower())

        active_keys = set(key_of(r) for _, r in active_chunk)

        # active records
        for rn, rec in active_chunk:
            comment = build_comment(rec)
            active_records.append({
                'Filial': BRANCH,
                'Kun turi': 'Toq',
                'Guruh': name,
                'Kurs': name,
                "O'qituvchi": teacher,
                'Ism': rec['ism'],
                'Familya': rec['familya'],
                'Telefon': rec['raqam'],
                "Qo'shilgan sana": rec['joined_date'],
                'Oxirgi davomat': rec['last_attended_date'],
                'Izoh': comment,
            })

        # left records, with dedupe against active_keys, and duplicate-within-left detection
        seen_left_keys = set()
        for chunk_idx, chunk in enumerate(left_chunks, start=1):
            for rn, rec in chunk:
                k = key_of(rec)
                if not rec['ism'] or not rec['familya']:
                    continue
                if k in active_keys:
                    # dominant: active wins, skip this left duplicate entirely
                    continue
                if k in seen_left_keys:
                    # duplicate within left listings too - keep first occurrence only
                    continue
                seen_left_keys.add(k)

                comment_parts = []
                base_comment = build_comment(rec)
                if base_comment:
                    comment_parts.append(base_comment)

                # "faqat ro'yxatga olingan" / "faqat sinov darsiga kelgan" classification
                if rec['only_no']:
                    comment_parts.append('faqat ro\'yxatga olingan')
                elif rec['total_yes_late'] > 0 and rec['total_yes_late'] <= 3:
                    # need to also verify they then stopped (i.e. not still ongoing - but since
                    # this is the "left" chunk by definition, they are no longer active)
                    comment_parts.append('faqat sinov darsiga kelgan')

                comment = "; ".join(comment_parts)

                left_records.append({
                    'Filial': BRANCH,
                    'Kun turi': 'Toq',
                    'Guruh': name,
                    'Kurs': name,
                    "O'qituvchi": teacher,
                    'Ism': rec['ism'],
                    'Familya': rec['familya'],
                    'Telefon': rec['raqam'],
                    "Qo'shilgan sana": rec['joined_date'],
                    'Oxirgi davomat': rec['last_attended_date'],
                    'Izoh': comment,
                })

    return {
        'closed_groups': closed_groups,
        'excluded_sheets': excluded_sheets,
        'active_records': active_records,
        'left_records': left_records,
    }


if __name__ == '__main__':
    data = main()
    print('closed_groups:', data['closed_groups'])
    print('excluded_sheets:', data['excluded_sheets'])
    print('active count:', len(data['active_records']))
    print('left count:', len(data['left_records']))
    only_no_count = sum(1 for r in data['left_records'] if "faqat ro'yxatga olingan" in r['Izoh'])
    trial_count = sum(1 for r in data['left_records'] if "faqat sinov darsiga kelgan" in r['Izoh'])
    print('faqat ro\'yxatga olingan:', only_no_count)
    print('faqat sinov darsiga kelgan:', trial_count)
