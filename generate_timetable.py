#!/usr/bin/env python3
import os
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, PatternFill

def main():
    weekdays = ["週一", "週二", "週三", "週四", "週五"]
    times = [
        "09:00~10:00",
        "10:00~11:00",
        "11:00~12:00",
        "12:00~13:00",
        "13:00~14:00",
        "14:00~15:00",
        "15:00~16:00",
        "16:00~17:00",
    ]

    courses = [
        {"name": "雲端化無線存取網路實務", "teacher": "劉恩成", "day": "週二", "start": "13:00", "end": "16:00"},
        {"name": "工程數學", "teacher": "郭慶祥", "day": "週二", "start": "09:00", "end": "12:00"},
        {"name": "電子學", "teacher": "吳長洲", "day": "週三", "start": "09:00", "end": "12:00"},
        {"name": "資料結構", "teacher": "邱機平", "day": "週四", "start": "13:00", "end": "16:00"},
    ]

    wb = Workbook()
    ws = wb.active
    ws.title = "Timetable"

    # Header
    ws.cell(row=1, column=1, value="時間")
    for i, d in enumerate(weekdays):
        ws.cell(row=1, column=2 + i, value=d)

    # Time slots
    for i, t in enumerate(times):
        cell = ws.cell(row=2 + i, column=1, value=t)
        cell.alignment = Alignment(horizontal='center', vertical='center')

    # Helper structures
    slots_count = len(times)
    occupancy = [[None for _ in range(slots_count)] for _ in weekdays]
    placed = []  # store placed course regions for possible conflict marking

    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    red_fill = PatternFill(start_color='FF9999', end_color='FF9999', fill_type='solid')

    def apply_cell_style(r, c, fill=None):
        cell = ws.cell(row=r, column=c)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = border
        if fill is not None:
            cell.fill = fill

    # Place courses
    conflict_regions = set()
    for course in courses:
        day = course['day']
        if day not in weekdays:
            print(f"警告：找不到星期 {day}，跳過 {course['name']}")
            continue
        d_idx = weekdays.index(day)
        start_h = int(course['start'].split(':')[0])
        end_h = int(course['end'].split(':')[0])
        start_slot = start_h - 9
        num_slots = end_h - start_h
        if start_slot < 0 or start_slot + num_slots > slots_count:
            print(f"警告：時間超出範圍，跳過 {course['name']}")
            continue

        # Check conflicts
        this_conflict = False
        conflicting_prev_names = set()
        for s in range(start_slot, start_slot + num_slots):
            if occupancy[d_idx][s] is not None:
                this_conflict = True
                conflicting_prev_names.add(occupancy[d_idx][s]['name'])

        top_row = 2 + start_slot
        bottom_row = top_row + num_slots - 1
        col = 2 + d_idx
        display = f"{course['name']}\n{course['teacher']}教授"

        # Merge cells for the course
        ws.merge_cells(start_row=top_row, start_column=col, end_row=bottom_row, end_column=col)
        ws.cell(row=top_row, column=col, value=display)

        # Mark occupancy and record placed region
        placed.append({
            'name': course['name'], 'day_idx': d_idx,
            'start_slot': start_slot, 'num_slots': num_slots,
            'top_row': top_row, 'bottom_row': bottom_row, 'col': col
        })
        for s in range(start_slot, start_slot + num_slots):
            occupancy[d_idx][s] = course

        # Style cells in merged region
        for r in range(top_row, bottom_row + 1):
            apply_cell_style(r, col)

        if this_conflict:
            # Print conflict information
            for prev_name in conflicting_prev_names:
                print(f"衝突：{course['name']} 與 {prev_name} 在 {day} 的時間區間重疊")
            # Mark this region for red fill
            conflict_regions.add(course['name'])
            # Also mark previous placed regions that overlap
            for prev in placed:
                if prev['name'] in conflicting_prev_names and prev['day_idx'] == d_idx:
                    conflict_regions.add(prev['name'])

    # Apply red fill to conflicting merged regions
    for region in placed:
        if region['name'] in conflict_regions:
            for r in range(region['top_row'], region['bottom_row'] + 1):
                ws.cell(row=r, column=region['col']).fill = red_fill

    # Apply border & style to header and time column and empty cells
    # Header
    for c in range(1, 2 + len(weekdays)):
        apply_cell_style(1, c)
    # Time column cells
    for r in range(2, 2 + slots_count):
        apply_cell_style(r, 1)

    # Empty weekday cells that weren't merged should still have border & alignment
    for c_idx in range(len(weekdays)):
        col = 2 + c_idx
        for r in range(2, 2 + slots_count):
            cell = ws.cell(row=r, column=col)
            # If cell is the top-left of a merged region, it already has style; if not, apply
            apply_cell_style(r, col)

    # Column widths
    ws.column_dimensions['A'].width = 14
    for i in range(len(weekdays)):
        col_letter = chr(ord('B') + i)
        ws.column_dimensions[col_letter].width = 24

    # Row heights for readability
    for r in range(1, 2 + slots_count):
        ws.row_dimensions[r].height = 30

    # Save next to the script
    out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), 'timetable.xlsx')
    wb.save(out_path)
    print(f"Saved timetable to {out_path}")

if __name__ == '__main__':
    main()
