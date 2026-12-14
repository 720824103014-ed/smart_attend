import io
from datetime import date, datetime
from typing import List, Dict, Any, Optional
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Styles
HEADER_FILL = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
HEADER_FONT = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
TITLE_FONT = Font(name="Calibri", size=14, bold=True, color="1F497D")
SUBTITLE_FONT = Font(name="Calibri", size=10, italic=True, color="595959")
TOTAL_FILL = PatternFill(start_color="DCE6F1", end_color="DCE6F1", fill_type="solid")
TOTAL_FONT = Font(name="Calibri", size=11, bold=True)
ZEBRA_FILL = PatternFill(start_color="F2F5F8", end_color="F2F5F8", fill_type="solid")

THIN_SIDE = Side(border_style="thin", color="D9D9D9")
BORDER_DATA = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_HEADER = Border(
    left=THIN_SIDE, right=THIN_SIDE, 
    top=Side(border_style="medium", color="1F497D"), 
    bottom=Side(border_style="medium", color="1F497D")
)
BORDER_TOTAL = Border(
    top=Side(border_style="thin", color="1F497D"),
    bottom=Side(border_style="double", color="1F497D")
)

def _style_headers(ws, row_idx: int, col_count: int):
    for col in range(1, col_count + 1):
        cell = ws.cell(row=row_idx, column=col)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER_HEADER
    ws.row_dimensions[row_idx].height = 26

def _autofit_columns(ws, max_cols: int):
    for col in range(1, max_cols + 1):
        col_letter = get_column_letter(col)
        max_len = 0
        for row in range(1, ws.max_row + 1):
            val = ws.cell(row=row, column=col).value
            if val is not None:
                lines = str(val).split("\n")
                line_max = max(len(l) for l in lines)
                if line_max > max_len:
                    max_len = line_max
        ws.column_dimensions[col_letter].width = max(max_len + 4, 12)

def _add_title_block(ws, title: str, subtitle: str, col_span: int = 6):
    ws.cell(row=1, column=1, value="HINDUSTHAN EDUCATIONAL INSTITUTIONS • SMARTATTEND").font = Font(name="Calibri", size=16, bold=True, color="1F497D")
    ws.cell(row=2, column=1, value=title).font = TITLE_FONT
    ws.cell(row=3, column=1, value=f"{subtitle} | Smart Campus Management System | Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S UTC')}").font = SUBTITLE_FONT
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = 18

def generate_student_import_template() -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Student_Import_Template"

    headers = [
        "Name",
        "Roll Number",
        "Campus",
        "Hostel",
        "Room Number",
        "Department",
        "Academic Year",
    ]
    for col_idx, h in enumerate(headers, 1):
        ws.cell(row=1, column=col_idx, value=h)
    _style_headers(ws, 1, len(headers))

    samples = [
        ["Arun Kumar", "26CS101", "HIT", "C1", "C1-101", "CSE", "Year 1"],
        ["Priya Dharshini", "26EC204", "HICET", "Deluxe", "D-204", "ECE", "Year 2"],
    ]
    for r_idx, row_vals in enumerate(samples, 2):
        for c_idx, val in enumerate(row_vals, 1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.border = BORDER_DATA

    _autofit_columns(ws, len(headers))
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def generate_students_workbook(students: List[Dict[str, Any]], title: str = "Student Master Database") -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Students"

    _add_title_block(ws, title, f"Total Students: {len(students)}", 8)

    headers = [
        "S.No", "Student ID", "Student UUID", "Roll Number", "Student Name", 
        "Campus", "Hostel", "Room No", "Department", "Academic Year", 
        "Status", "Registration Date"
    ]
    start_row = 5
    for col_idx, h in enumerate(headers, 1):
        ws.cell(row=start_row, column=col_idx, value=h)
    _style_headers(ws, start_row, len(headers))

    row_idx = start_row + 1
    for i, s in enumerate(students, 1):
        ws.cell(row=row_idx, column=1, value=i).alignment = Alignment(horizontal="center")
        ws.cell(row=row_idx, column=2, value=s.get("student_id", "")).alignment = Alignment(horizontal="center")
        ws.cell(row=row_idx, column=3, value=s.get("student_uuid", ""))
        ws.cell(row=row_idx, column=4, value=s.get("roll_number", "")).alignment = Alignment(horizontal="center")
        ws.cell(row=row_idx, column=5, value=s.get("name", ""))
        ws.cell(row=row_idx, column=6, value=s.get("campus_code", s.get("college", ""))).alignment = Alignment(horizontal="center")
        ws.cell(row=row_idx, column=7, value=str(s.get("hostel_code", s.get("hostel_id", "")))).alignment = Alignment(horizontal="center")
        ws.cell(row=row_idx, column=8, value=s.get("room_number", "") or "").alignment = Alignment(horizontal="center")
        ws.cell(row=row_idx, column=9, value=s.get("department", "")).alignment = Alignment(horizontal="center")
        ws.cell(row=row_idx, column=10, value=s.get("academic_year", "")).alignment = Alignment(horizontal="center")
        ws.cell(row=row_idx, column=11, value="Active" if s.get("is_active", True) else "Inactive").alignment = Alignment(horizontal="center")
        reg_date = s.get("registration_date")
        ws.cell(row=row_idx, column=12, value=str(reg_date) if reg_date else "").alignment = Alignment(horizontal="center")

        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=row_idx, column=c)
            cell.border = BORDER_DATA
            if i % 2 == 0:
                cell.fill = ZEBRA_FILL
        row_idx += 1

    ws.freeze_panes = "A6"
    ws.auto_filter.ref = f"A{start_row}:L{max(row_idx - 1, start_row)}"
    _autofit_columns(ws, len(headers))

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def generate_attendance_workbook(records: List[Dict[str, Any]], title: str = "Meal Attendance Report", subtitle: str = "") -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Attendance Logs"

    _add_title_block(ws, title, subtitle or f"Total Logs: {len(records)}", 9)

    headers = [
        "S.No", "Date", "Meal", "Roll Number", "Student Name", 
        "Campus", "Hostel", "Department", "Verification Method", "Match Score", "Time"
    ]
    start_row = 5
    for col_idx, h in enumerate(headers, 1):
        ws.cell(row=start_row, column=col_idx, value=h)
    _style_headers(ws, start_row, len(headers))

    row_idx = start_row + 1
    for i, r in enumerate(records, 1):
        ws.cell(row=row_idx, column=1, value=i).alignment = Alignment(horizontal="center")
        ws.cell(row=row_idx, column=2, value=str(r.get("date", ""))).alignment = Alignment(horizontal="center")
        ws.cell(row=row_idx, column=3, value=r.get("meal", "")).alignment = Alignment(horizontal="center")
        ws.cell(row=row_idx, column=4, value=r.get("roll_number", "")).alignment = Alignment(horizontal="center")
        ws.cell(row=row_idx, column=5, value=r.get("name", ""))
        ws.cell(row=row_idx, column=6, value=r.get("campus_code", r.get("college", ""))).alignment = Alignment(horizontal="center")
        ws.cell(row=row_idx, column=7, value=str(r.get("hostel_code", r.get("hostel_id", "")))).alignment = Alignment(horizontal="center")
        ws.cell(row=row_idx, column=8, value=r.get("department", "")).alignment = Alignment(horizontal="center")
        ws.cell(row=row_idx, column=9, value=r.get("verification_method", "Face Recognition")).alignment = Alignment(horizontal="center")
        
        score = r.get("match_score")
        if score is not None:
            score_cell = ws.cell(row=row_idx, column=10, value=round(float(score), 4))
            score_cell.alignment = Alignment(horizontal="right")
        else:
            ws.cell(row=row_idx, column=10, value="N/A").alignment = Alignment(horizontal="center")

        ts = r.get("timestamp")
        ws.cell(row=row_idx, column=11, value=str(ts)[:19] if ts else "").alignment = Alignment(horizontal="center")

        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=row_idx, column=c)
            cell.border = BORDER_DATA
            if i % 2 == 0:
                cell.fill = ZEBRA_FILL
        row_idx += 1

    # Total summary row
    ws.cell(row=row_idx, column=1, value="TOTAL")
    ws.cell(row=row_idx, column=2, value=f"{len(records)} meal entries")
    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=row_idx, column=c)
        cell.font = TOTAL_FONT
        cell.fill = TOTAL_FILL
        cell.border = BORDER_TOTAL

    ws.freeze_panes = "A6"
    ws.auto_filter.ref = f"A{start_row}:K{max(row_idx - 1, start_row)}"
    _autofit_columns(ws, len(headers))

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def generate_analytics_summary_workbook(
    title: str,
    period_label: str,
    meal_counts: Dict[str, int],
    campus_counts: Dict[str, int],
    hostel_counts: Dict[str, int],
    daily_trends: List[Dict[str, Any]],
) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Consumption Analytics"

    _add_title_block(ws, title, period_label, 6)

    # 1. Meal Session Breakdown
    ws.cell(row=5, column=1, value="Meal Session Breakdown").font = TITLE_FONT
    meal_headers = ["Meal Session", "Count Consumed", "Share of Total"]
    for c, h in enumerate(meal_headers, 1):
        ws.cell(row=6, column=c, value=h)
    _style_headers(ws, 6, 3)

    total_meals = sum(meal_counts.values()) or 1
    r = 7
    for meal_name in ["Breakfast", "Lunch", "Snacks", "Dinner"]:
        cnt = meal_counts.get(meal_name, 0)
        ws.cell(row=r, column=1, value=meal_name)
        ws.cell(row=r, column=2, value=cnt).alignment = Alignment(horizontal="right")
        ws.cell(row=r, column=3, value=f"{(cnt / total_meals) * 100:.1f}%").alignment = Alignment(horizontal="right")
        for c in range(1, 4):
            ws.cell(row=r, column=c).border = BORDER_DATA
        r += 1
    
    ws.cell(row=r, column=1, value="Total Meals Consumed").font = TOTAL_FONT
    ws.cell(row=r, column=2, value=sum(meal_counts.values())).font = TOTAL_FONT
    ws.cell(row=r, column=3, value="100.0%").font = TOTAL_FONT
    for c in range(1, 4):
        ws.cell(row=r, column=c).fill = TOTAL_FILL
        ws.cell(row=r, column=c).border = BORDER_TOTAL

    # 2. Campus Comparison (HIT vs HICET)
    r += 3
    ws.cell(row=r, column=1, value="Campus Consumption Comparison").font = TITLE_FONT
    r += 1
    campus_headers = ["Campus Code", "Campus Name", "Total Meals Consumed", "Percentage"]
    for c, h in enumerate(campus_headers, 1):
        ws.cell(row=r, column=c, value=h)
    _style_headers(ws, r, 4)
    r += 1

    campus_names = {
        "HIT": "Hindusthan Institute of Technology",
        "HICET": "Hindusthan College of Engineering and Technology"
    }
    for c_code, c_name in campus_names.items():
        cnt = campus_counts.get(c_code, 0)
        ws.cell(row=r, column=1, value=c_code).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=2, value=c_name)
        ws.cell(row=r, column=3, value=cnt).alignment = Alignment(horizontal="right")
        ws.cell(row=r, column=4, value=f"{(cnt / total_meals) * 100:.1f}%").alignment = Alignment(horizontal="right")
        for c in range(1, 5):
            ws.cell(row=r, column=c).border = BORDER_DATA
        r += 1

    # 3. Shared Hostel Breakdown
    r += 3
    ws.cell(row=r, column=1, value="Shared Hostels Consumption Breakdown").font = TITLE_FONT
    r += 1
    hostel_headers = ["Hostel Code", "Hostel Name", "Meals Consumed", "Percentage"]
    for c, h in enumerate(hostel_headers, 1):
        ws.cell(row=r, column=c, value=h)
    _style_headers(ws, r, 4)
    r += 1

    hostel_iter = hostel_counts.items() if hostel_counts else [
        (h_name, 0) for h_name in ["C1", "C2", "C3", "Normal", "Deluxe", "Ultra Deluxe", "Deeran", "Naksathra", "Jansi", "Outside Hostel"]
    ]
    for h_name, cnt in hostel_iter:
        ws.cell(row=r, column=1, value=str(h_name)).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=2, value=f"{h_name} (Common Mess)")
        ws.cell(row=r, column=3, value=cnt).alignment = Alignment(horizontal="right")
        ws.cell(row=r, column=4, value=f"{(cnt / total_meals) * 100:.1f}%").alignment = Alignment(horizontal="right")
        for c in range(1, 5):
            ws.cell(row=r, column=c).border = BORDER_DATA
        r += 1

    # 4. Daily Trend Breakdown (if provided)
    if daily_trends:
        r += 3
        ws.cell(row=r, column=1, value="Daily Attendance Trend").font = TITLE_FONT
        r += 1
        trend_headers = ["Date", "Day", "Breakfast", "Lunch", "Snacks", "Dinner", "Day Total"]
        for c, h in enumerate(trend_headers, 1):
            ws.cell(row=r, column=c, value=h)
        _style_headers(ws, r, 7)
        r += 1

        for dt in daily_trends:
            ws.cell(row=r, column=1, value=dt.get("date", "")).alignment = Alignment(horizontal="center")
            ws.cell(row=r, column=2, value=dt.get("day_name", "")).alignment = Alignment(horizontal="center")
            ws.cell(row=r, column=3, value=dt.get("Breakfast", 0)).alignment = Alignment(horizontal="right")
            ws.cell(row=r, column=4, value=dt.get("Lunch", 0)).alignment = Alignment(horizontal="right")
            ws.cell(row=r, column=5, value=dt.get("Snacks", 0)).alignment = Alignment(horizontal="right")
            ws.cell(row=r, column=6, value=dt.get("Dinner", 0)).alignment = Alignment(horizontal="right")
            ws.cell(row=r, column=7, value=dt.get("total", 0)).alignment = Alignment(horizontal="right")
            for c in range(1, 8):
                ws.cell(row=r, column=c).border = BORDER_DATA
            r += 1

    _autofit_columns(ws, 8)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

def generate_consolidated_workbook(
    all_students: List[Dict[str, Any]],
    attendance_records: List[Dict[str, Any]],
    daily_summary: Dict[str, Any],
    weekly_summary: Dict[str, Any],
    monthly_summary: Dict[str, Any],
) -> bytes:
    wb = openpyxl.Workbook()
    wb.remove(wb.active) # Remove default sheet

    def _write_student_sheet(sheet_title: str, sub_title: str, student_list: List[Dict[str, Any]]):
        ws = wb.create_sheet(title=sheet_title)
        _add_title_block(ws, sub_title, f"Records: {len(student_list)}", 8)
        headers = ["S.No", "UUID", "Roll Number", "Name", "Campus", "Hostel", "Room No", "Dept", "Year", "Status"]
        start_row = 5
        for col_idx, h in enumerate(headers, 1):
            ws.cell(row=start_row, column=col_idx, value=h)
        _style_headers(ws, start_row, len(headers))
        r = start_row + 1
        for i, s in enumerate(student_list, 1):
            ws.cell(row=r, column=1, value=i).alignment = Alignment(horizontal="center")
            ws.cell(row=r, column=2, value=s.get("student_uuid", ""))
            ws.cell(row=r, column=3, value=s.get("roll_number", "")).alignment = Alignment(horizontal="center")
            ws.cell(row=r, column=4, value=s.get("name", ""))
            ws.cell(row=r, column=5, value=s.get("campus_code", s.get("college", ""))).alignment = Alignment(horizontal="center")
            ws.cell(row=r, column=6, value=str(s.get("hostel_code", s.get("hostel_id", "")))).alignment = Alignment(horizontal="center")
            ws.cell(row=r, column=7, value=s.get("room_number", "") or "").alignment = Alignment(horizontal="center")
            ws.cell(row=r, column=8, value=s.get("department", "")).alignment = Alignment(horizontal="center")
            ws.cell(row=r, column=9, value=s.get("academic_year", "")).alignment = Alignment(horizontal="center")
            ws.cell(row=r, column=10, value="Active" if s.get("is_active", True) else "Inactive").alignment = Alignment(horizontal="center")
            for c in range(1, len(headers) + 1):
                cell = ws.cell(row=r, column=c)
                cell.border = BORDER_DATA
                if i % 2 == 0:
                    cell.fill = ZEBRA_FILL
            r += 1
        ws.freeze_panes = "A6"
        _autofit_columns(ws, len(headers))

    # 1. Student Master
    _write_student_sheet("Student Master", "Consolidated Student Master Database", all_students)

    # 2. HIT Students
    hit_students = [s for s in all_students if s.get("campus_code") == "HIT" or "HIT" in str(s.get("college", ""))]
    _write_student_sheet("HIT Students", "Hindusthan Institute of Technology (HIT) Students", hit_students)

    # 3. HICET Students
    hicet_students = [s for s in all_students if s.get("campus_code") == "HICET" or "HICET" in str(s.get("college", ""))]
    _write_student_sheet("HICET Students", "Hindusthan College of Engineering and Technology (HICET) Students", hicet_students)

    # 4-12. Shared Hostels Students
    for h_code, h_label in [
        ("C1", "C1"),
        ("C2", "C2"),
        ("C3", "C3"),
        ("NORMAL", "Normal"),
        ("DELUXE", "Deluxe"),
        ("ULTRA_DELUXE", "Ultra Deluxe"),
        ("DEERAN", "Deeran"),
        ("NAKSATHRA", "Naksathra"),
        ("JANSI", "Jansi"),
        ("OUTSIDE_HOSTEL", "Outside Hostel"),
    ]:
        h_students = [s for s in all_students if str(s.get("hostel_code", "")).upper() == h_code]
        _write_student_sheet(h_label[:31], f"{h_label} Enrolled Students", h_students)

    # 9. Attendance Logs
    ws_att = wb.create_sheet(title="Attendance Logs")
    _add_title_block(ws_att, "Recent Attendance Logs", f"Entries: {len(attendance_records)}", 9)
    att_headers = ["S.No", "Date", "Meal", "Roll Number", "Name", "Campus", "Hostel", "Method", "Score", "Timestamp"]
    start_row = 5
    for c, h in enumerate(att_headers, 1):
        ws_att.cell(row=start_row, column=c, value=h)
    _style_headers(ws_att, start_row, len(att_headers))
    r = start_row + 1
    for i, att in enumerate(attendance_records, 1):
        ws_att.cell(row=r, column=1, value=i).alignment = Alignment(horizontal="center")
        ws_att.cell(row=r, column=2, value=str(att.get("date", ""))).alignment = Alignment(horizontal="center")
        ws_att.cell(row=r, column=3, value=att.get("meal", "")).alignment = Alignment(horizontal="center")
        ws_att.cell(row=r, column=4, value=att.get("roll_number", "")).alignment = Alignment(horizontal="center")
        ws_att.cell(row=r, column=5, value=att.get("name", ""))
        ws_att.cell(row=r, column=6, value=att.get("campus_code", "")).alignment = Alignment(horizontal="center")
        ws_att.cell(row=r, column=7, value=str(att.get("hostel_code", ""))).alignment = Alignment(horizontal="center")
        ws_att.cell(row=r, column=8, value=att.get("verification_method", "Face Recognition")).alignment = Alignment(horizontal="center")
        ws_att.cell(row=r, column=9, value=round(float(att["match_score"]), 4) if att.get("match_score") is not None else "N/A")
        ws_att.cell(row=r, column=10, value=str(att.get("timestamp", ""))[:19]).alignment = Alignment(horizontal="center")
        for c in range(1, len(att_headers) + 1):
            cell = ws_att.cell(row=r, column=c)
            cell.border = BORDER_DATA
            if i % 2 == 0:
                cell.fill = ZEBRA_FILL
        r += 1
    ws_att.freeze_panes = "A6"
    _autofit_columns(ws_att, len(att_headers))

    # 10. Executive Analytics Summary
    ws_exec = wb.create_sheet(title="Executive Summary")
    _add_title_block(ws_exec, "Consolidated Food & Attendance Summary", "Enterprise Overview", 6)

    # Campus Totals
    ws_exec.cell(row=5, column=1, value="Campus Totals").font = TITLE_FONT
    ws_exec.cell(row=6, column=1, value="Campus").font = HEADER_FONT
    ws_exec.cell(row=6, column=1).fill = HEADER_FILL
    ws_exec.cell(row=6, column=2, value="Enrolled Students").font = HEADER_FONT
    ws_exec.cell(row=6, column=2).fill = HEADER_FILL

    ws_exec.cell(row=7, column=1, value="HIT (Hindusthan Institute of Technology)")
    ws_exec.cell(row=7, column=2, value=len(hit_students)).alignment = Alignment(horizontal="right")
    ws_exec.cell(row=8, column=1, value="HICET (Hindusthan College of Engineering and Technology)")
    ws_exec.cell(row=8, column=2, value=len(hicet_students)).alignment = Alignment(horizontal="right")
    ws_exec.cell(row=9, column=1, value="Total Enrolled Students").font = TOTAL_FONT
    ws_exec.cell(row=9, column=2, value=len(all_students)).font = TOTAL_FONT
    for r_idx in range(7, 10):
        for c_idx in range(1, 3):
            ws_exec.cell(row=r_idx, column=c_idx).border = BORDER_DATA

    _autofit_columns(ws_exec, 6)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
