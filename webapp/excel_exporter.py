"""Excel generator producing exact Pori-Tuan1-MXTG.xlsx layout and styling."""

from __future__ import annotations

import io
import math
import re
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

DAYS = ["mon", "tue", "wed", "thu", "fri"]
DAY_LABELS = ["Thứ 2", "Thứ 3", "Thứ 4", "Thứ 5", "Thứ 6"]

# Exact template colors from Pori-Tuan1-MXTG.xlsx
FILL_YELLOW = PatternFill("solid", fgColor="FFFF00")       # Row 4: day headers
FILL_CREAM = PatternFill("solid", fgColor="FFF2CC")        # Ms. Quỳnh & ECE Practice content
FILL_GREEN = PatternFill("solid", fgColor="92D050")        # Mr. Max
FILL_PEACH = PatternFill("solid", fgColor="FBE5D6")        # ECE Practice header & time cell
FILL_WHITE = PatternFill("solid", fgColor="FFFFFF")

THIN_SIDE = Side(style="thin", color="000000")
BORDER_ALL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)

COL_WIDTHS = {
    "A": 11.5,
    "B": 15.0,
    "C": 25.0,
    "D": 26.5,
    "E": 27.5,
    "F": 30.0,
    "G": 24.5,
}


def _estimate_row_height(
    texts: list[str],
    col_widths: list[float],
    font_size: float = 10.0,
    min_height: float = 26.0,
    line_height_factor: float = 1.48,
) -> float:
    """Compute a generous Excel row height so wrapped Vietnamese text never clips."""
    max_lines = 1
    for txt, width in zip(texts, col_widths):
        if not txt:
            continue
        # Approximate characters per line given Times New Roman width
        chars_per_line = max(12, int((width - 2.0) * (10.5 / font_size)))
        total_lines = 0
        for raw_line in str(txt).replace("\r\n", "\n").split("\n"):
            if not raw_line:
                total_lines += 1
            else:
                total_lines += max(1, math.ceil(len(raw_line) / chars_per_line))
        if total_lines > max_lines:
            max_lines = total_lines
    return max(min_height, round(max_lines * font_size * line_height_factor + 10.0, 2))


def _sanitize_sheet_name(name: str) -> str:
    cleaned = re.sub(r"[\[\]:*?/\\]", " ", (name or "Sheet1")).strip()
    return cleaned[:31] or "Sheet1"


def _is_holiday(holidays: Any, day: str) -> bool:
    if not holidays:
        return False
    if isinstance(holidays, (list, tuple, set)):
        return day in holidays
    if isinstance(holidays, dict):
        return bool(holidays.get(day))
    return False


def _set_holiday_merged_pair(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    top_row: int,
    bottom_row: int,
    col: int,
    font: Font,
    alignment: Alignment,
    fill: PatternFill | None = None,
) -> None:
    ws.merge_cells(start_row=top_row, start_column=col, end_row=bottom_row, end_column=col)
    top_cell = ws.cell(top_row, col, "NGHỈ LỄ")
    top_cell.font = font
    top_cell.alignment = alignment
    if fill is not None:
        top_cell.fill = fill
        ws.cell(bottom_row, col).fill = fill


def _write_plan_to_sheet(ws: openpyxl.worksheet.worksheet.Worksheet, plan: dict[str, Any]) -> None:
    """Populate a single worksheet with exact Pori-Tuan1-MXTG.xlsx layout."""
    # Column widths
    for col_letter, width in COL_WIDTHS.items():
        ws.column_dimensions[col_letter].width = width

    ts = plan.get("time_slots", {})
    hdr = plan.get("headers", {})
    ece_vn = plan.get("ece_vn", {})
    ece_fg = plan.get("ece_foreign", {})
    morning_act = plan.get("morning_activities", {})
    afternoon_act = plan.get("afternoon_activities", {})
    ece_prac = plan.get("ece_practice", {})
    playtime = plan.get("playtime", {})
    holidays = plan.get("holidays", {})

    # Fonts
    f_title = Font(name="Times New Roman", size=16, bold=True)
    f_11 = Font(name="Times New Roman", size=11, bold=False)
    f_11_b = Font(name="Times New Roman", size=11, bold=True)
    f_10 = Font(name="Times New Roman", size=10, bold=False)
    f_10_b = Font(name="Times New Roman", size=10, bold=True)

    # Alignments
    al_cc = Alignment(horizontal="center", vertical="center", wrap_text=True)
    al_lc = Alignment(horizontal="left", vertical="center", wrap_text=True)
    al_ct = Alignment(horizontal="center", vertical="top", wrap_text=True)
    al_lt = Alignment(horizontal="left", vertical="top", wrap_text=True)

    # Row 1: Main title
    ws["A1"] = plan.get("title", "KẾ HOẠCH GIẢNG DẠY")
    ws["A1"].font = f_title
    ws["A1"].alignment = al_cc
    ws.merge_cells("A1:G1")
    ws.row_dimensions[1].height = 26

    # Rows 2-3: Week/Theme info (A2:F3) + Class (G2) + Teachers (G3)
    week_num = plan.get("week_number", 1)
    date_range = (plan.get("date_range") or "").strip()
    theme_name = (plan.get("theme_name") or "").strip()
    info_line1 = f"Tuần {week_num}: {date_range}" if date_range else f"Tuần {week_num}"
    info_line2 = f"Chủ đề: {theme_name}" if theme_name else "Chủ đề:"
    ws["A2"] = f"{info_line1}\n{info_line2}"
    ws["A2"].font = f_11
    ws["A2"].alignment = al_lc
    ws.merge_cells("A2:F3")

    class_name = (plan.get("class_name") or "Pori").strip()
    ws["G2"] = f"Lớp: {class_name}"
    ws["G2"].font = f_11_b
    ws["G2"].alignment = al_cc

    teachers_raw = (plan.get("teachers") or "").strip()
    if teachers_raw and not teachers_raw.lower().startswith("giáo viên"):
        teachers_text = f"Giáo viên:\n{teachers_raw}"
    else:
        teachers_text = teachers_raw or "Giáo viên:"
    ws["G3"] = teachers_text
    ws["G3"].font = f_11
    ws["G3"].alignment = al_lc

    ws.row_dimensions[2].height = 20
    ws.row_dimensions[3].height = _estimate_row_height(
        [teachers_text], [COL_WIDTHS["G"]], font_size=11.0, min_height=56.0
    )

    # Row 4: Table headers
    ws["A4"] = "Thời gian"
    ws.merge_cells("A4:B4")
    for c in range(1, 3):
        ws.cell(4, c).fill = FILL_YELLOW
        ws.cell(4, c).font = f_11_b
        ws.cell(4, c).alignment = al_cc
    for idx, day_label in enumerate(DAY_LABELS):
        cell = ws.cell(4, 3 + idx, day_label)
        cell.font = f_11_b
        cell.fill = FILL_YELLOW
        cell.alignment = al_cc
    ws.row_dimensions[4].height = 22

    # Morning merged label A5:A16
    ws["A5"] = "Buổi sáng"
    ws["A5"].font = f_11
    ws["A5"].alignment = al_cc
    ws.merge_cells("A5:A16")

    # Routine rows in morning
    routine_rows = [
        (5, ts.get("welcome", "7h00 - 7h30"), "Đón trẻ & vui chơi"),
        (6, ts.get("exercise", "7h30 - 7h45"), "Thể dục sáng"),
        (7, ts.get("breakfast", "7h45 - 8h30"), "Ăn sáng"),
        (10, ts.get("snack_am", "9h00 - 9h15"), "Ăn bữa phụ"),
        (15, ts.get("lunch_nap", "10h15 - 13h50"), "Vệ sinh - ăn trưa - ngủ trưa"),
        (16, ts.get("afternoon_meal", "13h50 - 14h30"), "Ăn chiều"),
    ]
    for r_idx, t_str, label in routine_rows:
        ws.cell(r_idx, 2, t_str).font = f_11
        ws.cell(r_idx, 2).alignment = al_cc
        ws.cell(r_idx, 3, label).font = f_11
        ws.cell(r_idx, 3).alignment = al_cc
        ws.merge_cells(start_row=r_idx, start_column=3, end_row=r_idx, end_column=7)
        ws.row_dimensions[r_idx].height = 20

    day_col_widths = [COL_WIDTHS[get_column_letter(3 + i)] for i in range(5)]

    # Rows 8-9: ECE class with VN teacher (Ms. Quỳnh) - Cream fill
    ws.cell(8, 2, ts.get("ece_vn", "8h30 - 9h00")).font = f_11
    ws.cell(8, 2).alignment = al_cc
    ws.merge_cells("B8:B9")
    for r in (8, 9):
        ws.cell(r, 2).fill = FILL_CREAM

    ece_vn_title = hdr.get("ece_vn", "ECE class with Ms. Quỳnh")
    ece_vn_vals = []
    for i, d in enumerate(DAYS):
        col = 3 + i
        if _is_holiday(holidays, d):
            _set_holiday_merged_pair(ws, 8, 9, col, f_11_b, al_cc, FILL_CREAM)
            ece_vn_vals.append("NGHỈ LỄ")
            continue
        c_hdr = ws.cell(8, col, ece_vn_title)
        c_hdr.font = f_10_b
        c_hdr.fill = FILL_CREAM
        c_hdr.alignment = al_cc

        val = (ece_vn.get(d) or "").strip()
        ece_vn_vals.append(val)
        c_val = ws.cell(9, col, val)
        c_val.font = f_10
        c_val.fill = FILL_CREAM
        c_val.alignment = al_cc
    ws.row_dimensions[8].height = 22
    ws.row_dimensions[9].height = _estimate_row_height(
        ece_vn_vals, day_col_widths, font_size=10.0, min_height=70.0
    )

    # Rows 11-12: ECE class with Foreign teacher (Mr. Max) - Green fill
    ws.cell(11, 2, ts.get("ece_foreign", "9h15 - 9h45")).font = f_11
    ws.cell(11, 2).alignment = al_cc
    ws.merge_cells("B11:B12")
    for r in (11, 12):
        ws.cell(r, 2).fill = FILL_GREEN

    ece_fg_title = hdr.get("ece_foreign", "ECE class with Mr. Max")
    ece_fg_vals = []
    for i, d in enumerate(DAYS):
        col = 3 + i
        if _is_holiday(holidays, d):
            _set_holiday_merged_pair(ws, 11, 12, col, f_11_b, al_cc, FILL_GREEN)
            ece_fg_vals.append("NGHỈ LỄ")
            continue
        c_hdr = ws.cell(11, col, ece_fg_title)
        c_hdr.font = f_10_b
        c_hdr.fill = FILL_GREEN
        c_hdr.alignment = al_cc

        val = (ece_fg.get(d) or "").strip()
        ece_fg_vals.append(val)
        c_val = ws.cell(12, col, val)
        c_val.font = f_10
        c_val.fill = FILL_GREEN
        c_val.alignment = al_lc
    ws.row_dimensions[11].height = 22
    ws.row_dimensions[12].height = _estimate_row_height(
        ece_fg_vals, day_col_widths, font_size=10.0, min_height=68.0
    )

    # Rows 13-14: Morning curriculum (Hoạt động tập thể)
    ws.cell(13, 2, ts.get("morning_act", "9h45 - 10h15")).font = f_11
    ws.cell(13, 2).alignment = al_cc
    ws.merge_cells("B13:B14")

    m_hdr = hdr.get("morning_act", "Hoạt động tập thể")
    m_vals = []
    for i, d in enumerate(DAYS):
        col = 3 + i
        if _is_holiday(holidays, d):
            _set_holiday_merged_pair(ws, 13, 14, col, f_11_b, al_cc, None)
            m_vals.append("NGHỈ LỄ")
            continue
        c_hdr = ws.cell(13, col, m_hdr)
        c_hdr.font = f_11_b
        c_hdr.alignment = al_cc

        val = (morning_act.get(d) or "").strip()
        m_vals.append(val)
        c_val = ws.cell(14, col, val)
        c_val.font = f_11
        c_val.alignment = al_cc
    ws.row_dimensions[13].height = 20
    ws.row_dimensions[14].height = _estimate_row_height(
        m_vals, day_col_widths, font_size=11.0, min_height=38.0
    )

    # Afternoon merged label A17:A24
    ws["A17"] = "Buổi chiều"
    ws["A17"].font = f_11
    ws["A17"].alignment = al_cc
    ws.merge_cells("A17:A24")

    # Rows 17-18: Afternoon curriculum (Hoạt động tổng hợp Mon-Thu, Hoạt động tập thể Fri)
    ws.cell(17, 2, ts.get("afternoon_act", "14h30 - 15h00")).font = f_11
    ws.cell(17, 2).alignment = al_cc
    ws.merge_cells("B17:B18")

    af_hdr_mt = hdr.get("afternoon_act_mon_thu", "Hoạt động tổng hợp")
    af_hdr_fri = hdr.get("afternoon_act_fri", "Hoạt động tập thể")
    af_vals = []
    for i, d in enumerate(DAYS):
        col = 3 + i
        if _is_holiday(holidays, d):
            _set_holiday_merged_pair(ws, 17, 18, col, f_11_b, al_cc, None)
            af_vals.append("NGHỈ LỄ")
            continue
        c_hdr = ws.cell(17, col, af_hdr_fri if d == "fri" else af_hdr_mt)
        c_hdr.font = f_11_b
        c_hdr.alignment = al_cc

        val = (afternoon_act.get(d) or "").strip()
        af_vals.append(val)
        c_val = ws.cell(18, col, val)
        c_val.font = f_11
        c_val.alignment = al_cc if d == "fri" else al_ct
    ws.row_dimensions[17].height = 20
    ws.row_dimensions[18].height = _estimate_row_height(
        af_vals, day_col_widths, font_size=11.0, min_height=76.0
    )

    # Rows 19-20: ECE Practice - Peach header/time + Cream content
    ws.cell(19, 2, ts.get("ece_practice", "15h00 - 15h30")).font = f_11
    ws.cell(19, 2).alignment = al_cc
    ws.merge_cells("B19:B20")
    for r in (19, 20):
        ws.cell(r, 2).fill = FILL_PEACH

    prac_hdr = hdr.get("ece_practice", "ECE Practice")
    prac_vals = []
    for i, d in enumerate(DAYS):
        col = 3 + i
        if _is_holiday(holidays, d):
            _set_holiday_merged_pair(ws, 19, 20, col, f_11_b, al_cc, FILL_CREAM)
            prac_vals.append("NGHỈ LỄ")
            continue
        c_hdr = ws.cell(19, col, prac_hdr)
        c_hdr.font = f_10_b
        c_hdr.fill = FILL_PEACH
        c_hdr.alignment = al_cc

        val = (ece_prac.get(d) or "").strip()
        prac_vals.append(val)
        c_val = ws.cell(20, col, val)
        c_val.font = f_10
        c_val.fill = FILL_CREAM
        c_val.alignment = al_cc
    ws.row_dimensions[19].height = 22
    ws.row_dimensions[20].height = _estimate_row_height(
        prac_vals, day_col_widths, font_size=10.0, min_height=70.0
    )

    # Rows 21-22: Giờ chơi
    ws.cell(21, 2, ts.get("playtime", "15h30 - 16h00")).font = f_11
    ws.cell(21, 2).alignment = al_cc
    ws.merge_cells("B21:B22")

    play_hdr = hdr.get("playtime", "Giờ chơi")
    play_vals = []
    for i, d in enumerate(DAYS):
        col = 3 + i
        if _is_holiday(holidays, d):
            _set_holiday_merged_pair(ws, 21, 22, col, f_11_b, al_cc, FILL_WHITE)
            play_vals.append("NGHỈ LỄ")
            continue
        c_hdr = ws.cell(21, col, play_hdr)
        c_hdr.font = f_11_b
        c_hdr.alignment = al_cc

        val = (playtime.get(d) or "").strip()
        play_vals.append(val)
        c_val = ws.cell(22, col, val)
        c_val.font = f_10
        c_val.fill = FILL_WHITE
        c_val.alignment = al_cc
    ws.row_dimensions[21].height = 20
    ws.row_dimensions[22].height = _estimate_row_height(
        play_vals, day_col_widths, font_size=10.0, min_height=32.0
    )

    # Rows 23-24: Afternoon snack & dismissal
    for r_idx, t_str, label in [
        (23, ts.get("snack_pm", "16h00 - 16h15"), "Ăn phụ chiều"),
        (24, ts.get("dismissal", "16h15 - 17h30"), "Vệ sinh - Chơi tự do - Trả trẻ"),
    ]:
        ws.cell(r_idx, 2, t_str).font = f_11
        ws.cell(r_idx, 2).alignment = al_cc
        ws.cell(r_idx, 3, label).font = f_11
        ws.cell(r_idx, 3).alignment = al_cc
        ws.merge_cells(start_row=r_idx, start_column=3, end_row=r_idx, end_column=7)
        ws.row_dimensions[r_idx].height = 20

    # Apply thin borders to every cell inside A2:G24
    for r in range(2, 25):
        for c in range(1, 8):
            ws.cell(r, c).border = BORDER_ALL

    # Print / page setup: Landscape A4, fit to 1 page
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.top = 0.3
    ws.page_margins.bottom = 0.3
    ws.views.sheetView[0].showGridLines = True


def generate_single_week_xlsx(plan: dict[str, Any]) -> bytes:
    """Export one weekly plan as .xlsx bytes matching Pori-Tuan1-MXTG.xlsx."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = _sanitize_sheet_name(plan.get("class_name") or "Pori")
    _write_plan_to_sheet(ws, plan)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def generate_multi_week_xlsx(plans: list[dict[str, Any]]) -> bytes:
    """Export multiple weekly plans (e.g. Weeks 1-4 of a theme) into one multi-sheet .xlsx."""
    wb = openpyxl.Workbook()
    for idx, plan in enumerate(plans):
        sheet_title = _sanitize_sheet_name(
            f"{plan.get('class_name') or 'Pori'}-Tuan{plan.get('week_number', idx + 1)}"
        )
        ws = wb.active if idx == 0 else wb.create_sheet(title=sheet_title)
        ws.title = sheet_title
        _write_plan_to_sheet(ws, plan)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
