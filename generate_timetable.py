#!/usr/bin/env python3
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

# 課程資料（114 下學期）
courses = [
    {"name": "雲端化無線存取網路實務", "teacher": "劉恩成", "day": "週二", "time": "13:00~16:00"},
    {"name": "工程數學", "teacher": "郭慶祥", "day": "週二", "time": "09:00~12:00"},
    {"name": "電子學", "teacher": "吳長洲", "day": "週三", "time": "09:00~12:00"},
    {"name": "資料結構", "teacher": "邱機平", "day": "週四", "time": "13:00~16:00"},
]

days = ["週一", "週二", "週三", "週四", "週五"]
# 時間時段：從 09:00~10:00 到 16:00~17:00
slot_hours = list(range(9, 17))  # 9..16

def parse_time_range(s):
    # s 格式 e.g. '13:00~16:00'
    start_s, end_s = s.split('~')
    start_h = int(start_s.split(':')[0])
    end_h = int(end_s.split(':')[0])
    return start_h, end_h

def slot_label(h):
    return f"{h:02d}:00~{h+1:02d}:00"

def main():
    # 建立時段佔用表：day -> hour -> [course_idx,...]
    occupancy = {d: {h: [] for h in slot_hours} for d in days}
    course_ranges = []  # (day, start_h, end_h)

    for idx, c in enumerate(courses):
        start_h, end_h = parse_time_range(c['time'])
        course_ranges.append((c['day'], start_h, end_h))
        for h in range(start_h, end_h):
            if h in occupancy[c['day']]:
                occupancy[c['day']][h].append(idx)

    # 檢查衝突
    conflicts_slots = []  # list of (day, hour, [course_idx...])
    conflicts_courses = set()
    for d in days:
        for h in slot_hours:
            occ = occupancy[d][h]
            if len(occ) > 1:
                conflicts_slots.append((d, h, occ.copy()))
                for i in occ:
                    conflicts_courses.add(i)

    # 印出衝突提示
    if conflicts_slots:
        for d, h, occ in conflicts_slots:
            names = [courses[i]['name'] for i in occ]
            print(f"衝突：{d} {slot_label(h)} -> {', '.join(names)}")
    else:
        print("沒有偵測到時間衝突。")

    # 建立 Excel
    wb = Workbook()
    ws = wb.active
    ws.title = 'Timetable'

    # 樣式
    align = Alignment(horizontal='center', vertical='center', wrap_text=True)
    thin = Side(border_style='thin', color='000000')
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    conflict_fill = PatternFill(fill_type='solid', fgColor='FF9999')

    # Header
    ws.cell(row=1, column=1, value='時間')
    for i, d in enumerate(days):
        ws.cell(row=1, column=2 + i, value=d)

    # 時間欄位
    for idx, h in enumerate(slot_hours):
        row = idx + 2
        ws.cell(row=row, column=1, value=slot_label(h))
        ws.cell(row=row, column=1).alignment = align

    # 先畫格線和欄寬
    max_row = len(slot_hours) + 1
    max_col = 1 + len(days)
    for r in range(1, max_row + 1):
        ws.row_dimensions[r].height = 20
        for c in range(1, max_col + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = border

    ws.column_dimensions[get_column_letter(1)].width = 14
    for i in range(2, max_col + 1):
        ws.column_dimensions[get_column_letter(i)].width = 22

    # 依課程寫入（合併儲存格），若課程有衝突則填紅底
    for idx, c in enumerate(courses):
        day, start_h, end_h = course_ranges[idx]
        if day not in days:
            continue
        col = 2 + days.index(day)
        start_row = (start_h - slot_hours[0]) + 2
        end_row = (end_h - 1 - slot_hours[0]) + 2

        # 合併儲存格
        ws.merge_cells(start_row=start_row, start_column=col, end_row=end_row, end_column=col)
        top_cell = ws.cell(row=start_row, column=col)
        top_cell.value = f"{c['name']}\n{c['teacher']}教授"
        top_cell.alignment = align
        top_cell.border = border

        # 如果課程在衝突名單中，整個合併區塊填紅
        if idx in conflicts_courses:
            for r in range(start_row, end_row + 1):
                ws.cell(row=r, column=col).fill = conflict_fill
                ws.cell(row=r, column=col).border = border

    # 最後再把 header 與時間欄套樣式
    for c in range(1, max_col + 1):
        ws.cell(row=1, column=c).alignment = align
        ws.cell(row=1, column=c).border = border

    # 儲存檔案
    out = 'timetable.xlsx'
    wb.save(out)
    print(f'已輸出：{out}')


if __name__ == '__main__':
    try:
        main()
    except ImportError as e:
        print('需要 openpyxl，請先安裝：pip install openpyxl')
        raise
