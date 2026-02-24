from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter


def build_timetable(courses, out_filename="timetable.xlsx"):
    wb = Workbook()
    ws = wb.active
    ws.title = "Timetable"

    days = ["週一", "週二", "週三", "週四", "週五"]
    # Header
    ws.cell(row=1, column=1, value="時間")
    for i, d in enumerate(days, start=2):
        ws.cell(row=1, column=i, value=d)

    # Time slots 09:00~10:00 ... 16:00~17:00 (8 rows)
    time_slots = []
    for h in range(9, 17):
        start = f"{h:02d}:00"
        end = f"{h+1:02d}:00"
        time_slots.append(f"{start}~{end}")

    for idx, t in enumerate(time_slots, start=2):
        ws.cell(row=idx, column=1, value=t)

    # Styles
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    conflict_fill = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")

    # Grid to track occupancy: (day, hour_index) -> course_index
    occupancy = {}
    conflict_cells = set()
    conflicts = []

    # Helper: parse "HH:MM" -> hour int
    def hour_of(timestr):
        return int(timestr.split(":")[0])

    # First pass: detect conflicts
    for i, course in enumerate(courses):
        day = course["day"]  # e.g. '週二'
        start_h = hour_of(course["start"])  # e.g. 13
        end_h = hour_of(course["end"])  # e.g. 16
        for h in range(start_h, end_h):
            key = (day, h)
            if key in occupancy:
                other_idx = occupancy[key]
                conflicts.append((day, h, courses[other_idx], course))
                conflict_cells.add(key)
            else:
                occupancy[key] = i

    # Print conflict messages (group by day+hour)
    if conflicts:
        printed = set()
        for day, h, c1, c2 in conflicts:
            key = (day, h, c1["name"], c2["name"])
            if key in printed:
                continue
            printed.add(key)
            start = f"{h:02d}:00"
            end = f"{h+1:02d}:00"
            print(f"衝突: {day} {start}~{end} -> {c1['name']} 與 {c2['name']}")

    # Prepare column widths
    ws.column_dimensions[get_column_letter(1)].width = 14
    for col in range(2, 7):
        ws.column_dimensions[get_column_letter(col)].width = 26

    # Write cells and merge where necessary
    for i, course in enumerate(courses):
        day = course["day"]
        if day not in days:
            continue
        col = days.index(day) + 2
        start_h = hour_of(course["start"])  # e.g. 13
        end_h = hour_of(course["end"])  # e.g. 16
        start_row = (start_h - 9) + 2
        end_row = (end_h - 9) + 1
        # content two lines: course / teacher教授
        content = f"{course['name']}\n{course['teacher']}教授"

        if start_row == end_row:
            target = ws.cell(row=start_row, column=col)
            target.value = content
            target.alignment = align
            target.border = border
            if any(((day, h) in conflict_cells) for h in range(start_h, end_h)):
                target.fill = conflict_fill
        else:
            ws.merge_cells(start_row=start_row, start_column=col, end_row=end_row, end_column=col)
            target = ws.cell(row=start_row, column=col)
            target.value = content
            # apply style to all cells in merged range (borders + alignment + fill when conflict)
            for r in range(start_row, end_row + 1):
                c = ws.cell(row=r, column=col)
                c.alignment = align
                c.border = border
                if (day, r - 2 + 9) in conflict_cells:
                    c.fill = conflict_fill

    # Apply borders to header and time column
    for r in range(1, 2 + len(time_slots)):
        for c in range(1, 7):
            cell = ws.cell(row=r, column=c)
            # ensure headers and empty cells have borders and center alignment
            cell.border = border
            if c != 1:
                cell.alignment = align

    # Set row heights
    for r in range(1, 2 + len(time_slots)):
        ws.row_dimensions[r].height = 30

    wb.save(out_filename)
    print(f"已輸出 {out_filename}")


if __name__ == "__main__":
    # Hardcoded input as specified
    courses = [
        {"name": "雲端化無線存取網路實務", "teacher": "劉恩成", "day": "週二", "start": "13:00", "end": "16:00"},
        {"name": "工程數學", "teacher": "郭慶祥", "day": "週二", "start": "09:00", "end": "12:00"},
        {"name": "電子學", "teacher": "吳長洲", "day": "週三", "start": "09:00", "end": "12:00"},
        {"name": "資料結構", "teacher": "邱機平", "day": "週四", "start": "13:00", "end": "16:00"},
    ]

    build_timetable(courses)
