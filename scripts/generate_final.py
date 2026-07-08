import sys
sys.path.insert(0, '.')
from build_report import main
from xlsx_writer import XlsxWriter

COLUMNS = ['Filial', 'Kun turi', 'Guruh', 'Kurs', "O'qituvchi", 'Ism', 'Familya',
           'Telefon', "Qo'shilgan sana", 'Oxirgi davomat', 'Izoh']

DATE_COLS = {9, 10}  # 1-indexed column numbers for date fields (Qo'shilgan sana, Oxirgi davomat)


def write_records_sheet(sd, records):
    for ci, name in enumerate(COLUMNS, start=1):
        sd.cell(1, ci, name, style=1)
        sd.set_col_width(ci, 16 if ci not in (11,) else 55)
    sd.set_col_width(8, 26)  # Telefon can be long
    sd.set_col_width(3, 16)
    sd.set_col_width(4, 16)

    for ri, rec in enumerate(records, start=2):
        for ci, colname in enumerate(COLUMNS, start=1):
            val = rec.get(colname)
            if ci in DATE_COLS:
                if val is None:
                    sd.cell(ri, ci, None)
                else:
                    sd.cell(ri, ci, val, cell_type='date', style=2)
            else:
                sd.cell(ri, ci, val if val is not None else '')
    return len(records)


def write_closed_groups_sheet(sd, closed_groups):
    sd.cell(1, 1, 'Yopilgan guruh nomi', style=1)
    sd.set_col_width(1, 30)
    for i, name in enumerate(closed_groups, start=2):
        sd.cell(i, 1, name)


def write_excluded_sheets_sheet(sd, excluded):
    sd.cell(1, 1, 'Tab nomi', style=1)
    sd.cell(1, 2, 'Chetlashtirish sababi', style=1)
    sd.set_col_width(1, 24)
    sd.set_col_width(2, 60)
    for i, item in enumerate(excluded, start=2):
        sd.cell(i, 1, item['name'])
        sd.cell(i, 2, item['reason'])


def write_dashboard_sheet(sd, active_records, left_records, active_last_row, left_last_row):
    r = 1
    sd.cell(r, 1, 'Ko\'rsatkich', style=1)
    sd.cell(r, 2, 'Qiymat', style=1)
    sd.set_col_width(1, 34)
    sd.set_col_width(2, 14)
    r += 1

    active_range = f"'Faol o''quvchilar'!F2:F{max(active_last_row,2)}"
    left_range = f"'Ketganlar'!F2:F{max(left_last_row,2)}"

    sd.cell(r, 1, "Jami FAOL o'quvchilar")
    sd.cell(r, 2, value=len(active_records), formula=f'COUNTA({active_range})')
    r += 1
    sd.cell(r, 1, 'Jami KETGAN o\'quvchilar (barcha turlari bilan)')
    sd.cell(r, 2, value=len(left_records), formula=f'COUNTA({left_range})')
    r += 1

    only_no_count = sum(1 for rec in left_records if "faqat ro'yxatga olingan" in rec['Izoh'])
    trial_count = sum(1 for rec in left_records if "faqat sinov darsiga kelgan" in rec['Izoh'])
    left_izoh_range = f"'Ketganlar'!K2:K{max(left_last_row,2)}"
    sd.cell(r, 1, "  - shundan: faqat ro'yxatga olingan (umuman kelmagan)")
    sd.cell(r, 2, value=only_no_count, formula=f'COUNTIF({left_izoh_range},"*ro\'yxatga olingan*")')
    r += 1
    sd.cell(r, 1, '  - shundan: faqat sinov darsiga kelgan (max 3 marta)')
    sd.cell(r, 2, value=trial_count, formula=f'COUNTIF({left_izoh_range},"*sinov darsiga kelgan*")')
    r += 2

    sd.cell(r, 1, "Guruh bo'yicha taqsimot", style=3)
    r += 1
    sd.cell(r, 1, 'Guruh', style=1)
    sd.cell(r, 2, 'Faol', style=1)
    sd.cell(r, 3, 'Ketgan', style=1)
    sd.set_col_width(3, 14)
    r += 1

    groups = []
    seen = set()
    for rec in active_records + left_records:
        g = rec['Guruh']
        if g not in seen:
            seen.add(g)
            groups.append(g)

    active_guruh_range = f"'Faol o''quvchilar'!C2:C{max(active_last_row,2)}"
    left_guruh_range = f"'Ketganlar'!C2:C{max(left_last_row,2)}"

    for g in groups:
        active_cnt = sum(1 for rec in active_records if rec['Guruh'] == g)
        left_cnt = sum(1 for rec in left_records if rec['Guruh'] == g)
        sd.cell(r, 1, g)
        sd.cell(r, 2, value=active_cnt, formula=f'COUNTIF({active_guruh_range},"{g}")')
        sd.cell(r, 3, value=left_cnt, formula=f'COUNTIF({left_guruh_range},"{g}")')
        r += 1


def run():
    data = main()
    w = XlsxWriter()

    sd_active = w.add_sheet("Faol o'quvchilar")
    active_last_row = write_records_sheet(sd_active, data['active_records']) + 1

    sd_left = w.add_sheet('Ketganlar')
    left_last_row = write_records_sheet(sd_left, data['left_records']) + 1

    sd_dash = w.add_sheet('Dashboard')
    write_dashboard_sheet(sd_dash, data['active_records'], data['left_records'], active_last_row, left_last_row)

    sd_closed = w.add_sheet('Yopilgan guruhlar')
    write_closed_groups_sheet(sd_closed, data['closed_groups'])

    sd_excluded = w.add_sheet('Chetlashtirilgan tablar')
    write_excluded_sheets_sheet(sd_excluded, data['excluded_sheets'])

    out_path = '../Toq_Bulvar_Tahlil.xlsx'
    w.save(out_path)
    print('Saved to', out_path)
    print('Active:', len(data['active_records']), 'Left:', len(data['left_records']))
    print('Closed groups:', len(data['closed_groups']))
    print('Excluded sheets:', len(data['excluded_sheets']))


if __name__ == '__main__':
    run()
