"""Parsers for Google Sheets ECE schedules and PORI .docx curriculum files."""

from __future__ import annotations

import io
import os
import re
import unicodedata
import zipfile
from typing import Any

import docx
import openpyxl
import requests

DEFAULT_GSHEET_URL = (
    "https://docs.google.com/spreadsheets/d/1WqhQwhLqQiyJYDAl4bbVyw6MW8wlPQ7n/htmlview"
)
DEFAULT_PORI_DIR = r"E:\MAY\PORI"

SUBJECT_CATALOG = {
    "NTST": {"code": "NTST", "name": "Nghệ thuật sáng tạo", "prefix": "NTST"},
    "KH": {"code": "KH", "name": "Khoa học", "prefix": "KH"},
    "TCSK": {"code": "TCSK", "name": "Thể chất & Sức khỏe", "prefix": "TCSK"},
    "CXXH": {"code": "CXXH", "name": "Cảm xúc xã hội", "prefix": "CXXH"},
    "TOAN": {"code": "TOAN", "name": "Toán học", "prefix": "Toán"},
    "NN": {"code": "NN", "name": "Ngôn ngữ", "prefix": "NN"},
}

DAYS = ["mon", "tue", "wed", "thu", "fri"]


def extract_gsheet_id(url_or_id: str) -> str:
    """Extract spreadsheet ID from any Google Sheets URL or bare ID."""
    text = (url_or_id or "").strip()
    if not text:
        raise ValueError("Vui lòng nhập link Google Sheets.")
    m = re.search(r"/spreadsheets/d/([a-zA-Z0-9_-]+)", text)
    if m:
        return m.group(1)
    if re.fullmatch(r"[a-zA-Z0-9_-]{20,}", text):
        return text
    raise ValueError(
        "Không tìm thấy Spreadsheet ID hợp lệ trong link Google Sheets."
    )


def fetch_gsheet_bytes(url_or_id: str, timeout: int = 25) -> bytes:
    """Download a public Google Sheet as .xlsx bytes."""
    sheet_id = extract_gsheet_id(url_or_id)
    export_url = (
        f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx"
    )
    resp = requests.get(
        export_url,
        timeout=timeout,
        headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"},
    )
    if resp.status_code != 200:
        raise ValueError(
            f"Không thể tải Google Sheet (HTTP {resp.status_code}). "
            "Hãy đảm bảo link được chia sẻ chế độ 'Bất kỳ ai có đường liên kết đều có thể xem'."
        )
    content_type = resp.headers.get("Content-Type", "")
    if "html" in content_type.lower() and not resp.content.startswith(b"PK"):
        raise ValueError(
            "Google Sheet trả về trang HTML thay vì file Excel. "
            "Hãy kiểm tra quyền chia sẻ công khai của link."
        )
    return resp.content


def _cell_text(val: Any) -> str:
    if val is None:
        return ""
    s = str(val)
    # Normalize CRLF and trim trailing spaces per line
    lines = [line.rstrip() for line in s.replace("\r\n", "\n").replace("\r", "\n").split("\n")]
    return "\n".join(lines).strip()


def _get_col_a_merge_end(ws: openpyxl.worksheet.worksheet.Worksheet, row: int) -> int:
    """If cell A{row} is the start of a vertical merge, return its end row."""
    for mr in ws.merged_cells.ranges:
        if mr.min_col == 1 and mr.min_row == row:
            return mr.max_row
    return row


def _collect_day_text(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    r_start: int,
    r_end: int,
    col_idx: int,
) -> str:
    """Collect distinct non-empty lines from col_idx across [r_start, r_end]."""
    parts: list[str] = []
    for r in range(r_start, r_end + 1):
        val = ws.cell(r, col_idx).value
        if val is None:
            continue
        txt = _cell_text(val)
        if txt:
            parts.append(txt)
    return "\n".join(parts).strip()


def _parse_single_ece_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
) -> dict[str, Any]:
    """Parse an ECE class tab (e.g., PORI&KUOPIO, VANTAA, HELSINKI) into blocks & weeks."""
    max_row = ws.max_row or 0
    max_col = min(ws.max_column or 6, 10)

    # Detect day columns (default B=2..F=6)
    day_cols = [2, 3, 4, 5, 6]
    current_period = ""
    weeks: list[dict[str, Any]] = []
    r = 1
    while r <= max_row:
        a_val = _cell_text(ws.cell(r, 1).value)
        row_vals = [_cell_text(ws.cell(r, c).value) for c in range(1, min(max_col, 7) + 1)]

        # Detect MON..FRI header row
        upper_vals = [v.upper() for v in row_vals]
        if "MON" in upper_vals and ("TUE" in upper_vals or "WED" in upper_vals):
            found_cols = []
            for key in ["MON", "TUE", "WED", "THU", "FRI"]:
                if key in upper_vals:
                    found_cols.append(upper_vals.index(key) + 1)
            if len(found_cols) == 5:
                day_cols = found_cols
            r += 1
            continue

        # Detect period header row (e.g. merged A:F like "30/11- 25/12")
        if a_val and not re.match(r"^(WEEK|TUẦN|TEACHER|MR\.?|MS\.?)", a_val, re.I):
            is_banner = False
            for mr in ws.merged_cells.ranges:
                if mr.min_row == r and mr.min_col == 1 and mr.max_col >= 5:
                    is_banner = True
                    break
            if is_banner and re.search(r"\d", a_val):
                current_period = a_val
            elif is_banner and a_val.lower() not in ("kế hoạch giảng dạy",):
                # New unnamed block (like "hh" placeholder in sheet)
                current_period = a_val
            r += 1
            continue

        # Detect WEEK row
        if re.match(r"^(WEEK|TUẦN)\s*\d+", a_val, re.I):
            r_end = _get_col_a_merge_end(ws, r)
            # If not merged, extend until next non-empty col A
            if r_end == r:
                probe = r + 1
                while probe <= max_row and not _cell_text(ws.cell(probe, 1).value):
                    # Stop if completely empty row followed by banner/header
                    has_any = any(
                        _cell_text(ws.cell(probe, c).value) for c in day_cols
                    )
                    if not has_any:
                        break
                    r_end = probe
                    probe += 1

            vn_teacher_days = {
                DAYS[i]: _collect_day_text(ws, r, r_end, day_cols[i])
                for i in range(5)
            }

            # Look ahead for foreign teacher row (e.g. "Teacher Max")
            next_r = r_end + 1
            while next_r <= max_row and not any(
                _cell_text(ws.cell(next_r, c).value) for c in [1] + day_cols
            ):
                next_r += 1
                # Don't skip more than 1 blank row
                if next_r > r_end + 2:
                    break

            foreign_label = "Teacher Max"
            foreign_teacher_days = {d: "" for d in DAYS}
            consumed_until = r_end

            if next_r <= max_row:
                next_a = _cell_text(ws.cell(next_r, 1).value)
                if next_a and re.match(r"^(TEACHER|MR\.?|MS\.?|FOREIGN|GVNN)", next_a, re.I):
                    foreign_label = next_a.split("\n")[0].strip()
                    f_end = _get_col_a_merge_end(ws, next_r)
                    if f_end == next_r:
                        probe = next_r + 1
                        while probe <= max_row and not _cell_text(ws.cell(probe, 1).value):
                            has_any = any(
                                _cell_text(ws.cell(probe, c).value) for c in day_cols
                            )
                            if not has_any:
                                break
                            f_end = probe
                            probe += 1
                    foreign_teacher_days = {
                        DAYS[i]: _collect_day_text(ws, next_r, f_end, day_cols[i])
                        for i in range(5)
                    }
                    consumed_until = f_end

            # Extract week number and topic
            wm = re.match(r"^(?:WEEK|TUẦN)\s*(\d+)\s*(.*)$", a_val.replace("\n", " "), re.I)
            week_num = int(wm.group(1)) if wm else len(weeks) + 1
            topic = wm.group(2).strip(" -()") if wm else ""
            has_content = any(vn_teacher_days.values()) or any(foreign_teacher_days.values())

            label = f"Week {week_num}"
            if topic:
                label += f" ({topic})"
            if current_period:
                label = f"[{current_period}] {label}"

            weeks.append(
                {
                    "id": f"w{len(weeks) + 1}",
                    "week_number": week_num,
                    "raw_title": a_val.replace("\n", " "),
                    "topic": topic,
                    "period": current_period,
                    "label": label,
                    "has_content": has_content,
                    "vn_teacher": vn_teacher_days,
                    "foreign_teacher_label": foreign_label,
                    "foreign_teacher": foreign_teacher_days,
                }
            )
            r = consumed_until + 1
            continue

        r += 1

    return {
        "name": ws.title,
        "weeks": weeks,
        "non_empty_weeks": sum(1 for w in weeks if w["has_content"]),
    }


def _parse_schedule_sheet(ws: openpyxl.worksheet.worksheet.Worksheet) -> list[dict[str, Any]]:
    """Parse optional 'Lịch dạy' sheet to show teacher time slots per class."""
    rows_out: list[dict[str, Any]] = []
    max_row = ws.max_row or 0
    max_col = min(ws.max_column or 7, 10)
    headers = []
    header_row = None
    for r in range(1, min(6, max_row + 1)):
        vals = [_cell_text(ws.cell(r, c).value) for c in range(1, max_col + 1)]
        if any(v.upper() in ("PORI", "KUOPIO", "VANTAA", "HELSINKI") for v in vals):
            headers = vals
            header_row = r
            break
    if not header_row:
        return rows_out

    current_session = ""
    for r in range(header_row + 1, max_row + 1):
        sess = _cell_text(ws.cell(r, 1).value)
        if sess:
            current_session = sess
        time_slot = _cell_text(ws.cell(r, 2).value)
        if not time_slot:
            continue
        entry: dict[str, Any] = {"session": current_session, "time": time_slot, "classes": {}}
        for c in range(3, len(headers) + 1):
            cls_name = headers[c - 1]
            if cls_name:
                val = _cell_text(ws.cell(r, c).value)
                if val:
                    entry["classes"][cls_name] = val
        rows_out.append(entry)
    return rows_out


def parse_gsheet_workbook(xlsx_bytes: bytes) -> dict[str, Any]:
    """Parse downloaded Google Sheet .xlsx bytes into structured tabs and weeks."""
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
    tabs = []
    schedule_info = []
    for name in wb.sheetnames:
        ws = wb[name]
        parsed = _parse_single_ece_sheet(ws)
        if parsed["weeks"]:
            tabs.append(parsed)
        elif "lịch" in name.lower() or "schedule" in name.lower():
            schedule_info = _parse_schedule_sheet(ws)
    return {
        "sheet_names": [t["name"] for t in tabs],
        "tabs": tabs,
        "schedule_info": schedule_info,
    }


# ---------------------------------------------------------------------------
# PORI .docx Curriculum Parser
# ---------------------------------------------------------------------------

def _strip_accents(text: str) -> str:
    nfkd = unicodedata.normalize("NFKD", text)
    return "".join(ch for ch in nfkd if not unicodedata.combining(ch)).replace("đ", "d").replace("Đ", "D")


def make_theme_abbrev(theme_name: str) -> str:
    """Create uppercase acronym from Vietnamese theme name, e.g. 'Mùa xuân thức giấc' -> 'MXTG'."""
    words = re.findall(r"[A-Za-zÀ-ỹ0-9]+", theme_name)
    letters = [_strip_accents(w)[0].upper() for w in words if _strip_accents(w)]
    return "".join(letters[:8]) or "CD"


def format_date_range_vn(raw_range: str) -> str:
    """Convert '28-12 đến 22-1' -> 'Từ ngày 28 tháng 12 Đến ngày 22 tháng 1.'"""
    cleaned = raw_range.strip()
    m = re.search(
        r"(\d{1,2})\s*[-/]\s*(\d{1,2})\s*(?:đến|đên|-|–)\s*(\d{1,2})\s*[-/]\s*(\d{1,2})",
        cleaned,
        re.I,
    )
    if m:
        d1, m1, d2, m2 = int(m.group(1)), int(m.group(2)), int(m.group(3)), int(m.group(4))
        return f"Từ ngày {d1} tháng {m1} Đến ngày {d2} tháng {m2}."
    return cleaned


def _detect_subject_from_text(raw_text: str) -> str:
    target_no_acc = _strip_accents((raw_text or "").lower())
    if "ntst" in target_no_acc or "nghe thuat" in target_no_acc or "creative arts" in target_no_acc:
        return "NTST"
    if "tc va sk" in target_no_acc or "tcsk" in target_no_acc or "the chat" in target_no_acc or "physical" in target_no_acc:
        return "TCSK"
    if "toan" in target_no_acc or "number" in target_no_acc or "math" in target_no_acc:
        return "TOAN"
    if "ngon ngu" in target_no_acc or "language" in target_no_acc or re.search(r"\bnn\b", target_no_acc):
        return "NN"
    if re.search(r"\bkh\b", target_no_acc) or "khoa hoc" in target_no_acc or "science" in target_no_acc:
        return "KH"
    if "cxxh" in target_no_acc or "cam xuc" in target_no_acc:
        return "CXXH"
    return "OTHER"


def detect_subject_code(filename: str, header_text: str = "") -> str:
    """Identify subject code from filename first; only inspect header text if filename yields OTHER."""
    by_name = _detect_subject_from_text(filename)
    if by_name != "OTHER":
        return by_name
    return _detect_subject_from_text(header_text)


def parse_docx_bytes(data: bytes, filename: str) -> dict[str, Any]:
    """Parse a single Ivy Nordic curriculum .docx file into metadata and lessons (Tiết 1..8)."""
    doc = docx.Document(io.BytesIO(data))
    paragraphs = [p.text.strip() for p in doc.paragraphs if p.text and p.text.strip()]
    header_snippet = " ".join(paragraphs[:12])
    subject_code = detect_subject_code(filename, header_snippet)

    # Extract theme title and date from header if present
    doc_theme_name = ""
    doc_theme_num = None
    doc_date_raw = ""
    for p in paragraphs[:15]:
        tm = re.match(r"^Chủ đề\s*(\d+)\s*[:\-–]\s*(.+)$", p, re.I)
        if tm:
            doc_theme_num = int(tm.group(1))
            doc_theme_name = tm.group(2).strip()
        elif re.match(r"^\d{1,2}\s*[-/]\s*\d{1,2}\s*[-–đến]+\s*\d{1,2}\s*[-/]\s*\d{1,2}$", p, re.I):
            doc_date_raw = p

    lessons: list[dict[str, Any]] = []
    current_lesson: dict[str, Any] | None = None

    tiet_re = re.compile(
        r"^Tiết\s*(\d+)\s*(?:\(([^)]+)\))?\s*[:.\-–]?\s*(.*)$",
        re.IGNORECASE,
    )

    for p in paragraphs:
        m = tiet_re.match(p)
        if m:
            if current_lesson is not None:
                lessons.append(current_lesson)
            num_label = int(m.group(1))
            subtype = (m.group(2) or "").strip()
            title = (m.group(3) or "").strip()
            seq = len(lessons) + 1
            formatted = format_lesson_for_cell(subject_code, subtype, title)
            current_lesson = {
                "index": seq,
                "doc_number": num_label,
                "subtype": subtype,
                "title": title,
                "raw": p,
                "formatted": formatted,
                "goal": "",
                "prep": "",
            }
        elif current_lesson is not None:
            clean_p = p.lstrip("•-* \t").strip()
            if re.match(r"^Mục tiêu\s*:", clean_p, re.I) and not current_lesson["goal"]:
                current_lesson["goal"] = re.sub(r"^Mục tiêu\s*:\s*", "", clean_p, flags=re.I)
            elif re.match(r"^Chuẩn bị\s*:", clean_p, re.I) and not current_lesson["prep"]:
                current_lesson["prep"] = re.sub(r"^Chuẩn bị\s*:\s*", "", clean_p, flags=re.I)

    if current_lesson is not None:
        lessons.append(current_lesson)

    return {
        "filename": filename,
        "subject_code": subject_code,
        "subject_name": SUBJECT_CATALOG.get(subject_code, {}).get("name", subject_code),
        "doc_theme_number": doc_theme_num,
        "doc_theme_name": doc_theme_name,
        "doc_date_raw": doc_date_raw,
        "lessons": lessons,
    }


def format_lesson_for_cell(subject_code: str, subtype: str, title: str) -> str:
    """Format a lesson title the same way as Pori-Tuan1-MXTG.xlsx."""
    prefix = SUBJECT_CATALOG.get(subject_code, {}).get("prefix", subject_code)
    if subject_code == "NTST" and subtype:
        return f"NTST ({subtype}): {title}"
    return f"{prefix}: {title}"


def parse_theme_folder_name(folder_name: str) -> dict[str, Any]:
    """Parse folder name like 'Kuopio- Chủ đề 1(28-12 đến 22-1)- Mùa xuân thức giấc'."""
    m = re.search(
        r"Chủ đề\s*(\d+)\s*\(([^)]+)\)\s*[-–]\s*(.+)$",
        folder_name.strip(),
        re.IGNORECASE,
    )
    if m:
        num = int(m.group(1))
        raw_dates = m.group(2).strip()
        title = m.group(3).strip()
        # Capitalize first letter nicely if lowercase
        if title and title[0].islower():
            title = title[0].upper() + title[1:]
        return {
            "theme_number": num,
            "raw_dates": raw_dates,
            "formatted_dates": format_date_range_vn(raw_dates),
            "theme_name": title,
            "abbrev": make_theme_abbrev(title),
        }
    return {
        "theme_number": 999,
        "raw_dates": "",
        "formatted_dates": "",
        "theme_name": folder_name.strip(),
        "abbrev": make_theme_abbrev(folder_name),
    }


def scan_local_pori_dir(root_dir: str) -> list[dict[str, Any]]:
    """Scan a local directory containing theme subfolders or directly containing .docx files."""
    if not os.path.isdir(root_dir):
        raise ValueError(f"Thư mục không tồn tại: {root_dir}")

    entries = os.listdir(root_dir)
    subdirs = [
        d for d in entries if os.path.isdir(os.path.join(root_dir, d)) and not d.startswith(".")
    ]
    direct_docx = [
        f for f in entries if f.lower().endswith(".docx") and not f.startswith("~$")
    ]

    themes: list[dict[str, Any]] = []

    if subdirs:
        for sd in subdirs:
            sd_path = os.path.join(root_dir, sd)
            docx_files = sorted(
                f for f in os.listdir(sd_path)
                if f.lower().endswith(".docx") and not f.startswith("~$")
            )
            if not docx_files:
                continue
            meta = parse_theme_folder_name(sd)
            subjects: dict[str, Any] = {}
            for fn in docx_files:
                with open(os.path.join(sd_path, fn), "rb") as fh:
                    parsed = parse_docx_bytes(fh.read(), fn)
                code = parsed["subject_code"]
                subjects[code] = parsed
                if meta["theme_number"] == 999 and parsed["doc_theme_number"]:
                    meta["theme_number"] = parsed["doc_theme_number"]
                if not meta["raw_dates"] and parsed["doc_date_raw"]:
                    meta["raw_dates"] = parsed["doc_date_raw"]
                    meta["formatted_dates"] = format_date_range_vn(parsed["doc_date_raw"])

            themes.append(
                {
                    "id": f"theme_{meta['theme_number']}_{meta['abbrev']}",
                    "folder_name": sd,
                    "theme_number": meta["theme_number"],
                    "theme_name": meta["theme_name"],
                    "raw_dates": meta["raw_dates"],
                    "formatted_dates": meta["formatted_dates"],
                    "abbrev": meta["abbrev"],
                    "subjects": subjects,
                }
            )
    elif direct_docx:
        # Root directory itself is a single theme folder
        meta = parse_theme_folder_name(os.path.basename(root_dir.rstrip("\\/")))
        subjects = {}
        for fn in sorted(direct_docx):
            with open(os.path.join(root_dir, fn), "rb") as fh:
                parsed = parse_docx_bytes(fh.read(), fn)
            subjects[parsed["subject_code"]] = parsed
            if parsed["doc_theme_name"] and meta["theme_number"] == 999:
                meta["theme_name"] = parsed["doc_theme_name"]
                meta["abbrev"] = make_theme_abbrev(parsed["doc_theme_name"])
            if parsed["doc_theme_number"] and meta["theme_number"] == 999:
                meta["theme_number"] = parsed["doc_theme_number"]
            if parsed["doc_date_raw"] and not meta["raw_dates"]:
                meta["raw_dates"] = parsed["doc_date_raw"]
                meta["formatted_dates"] = format_date_range_vn(parsed["doc_date_raw"])

        themes.append(
            {
                "id": f"theme_{meta['theme_number']}_{meta['abbrev']}",
                "folder_name": os.path.basename(root_dir.rstrip("\\/")),
                "theme_number": meta["theme_number"],
                "theme_name": meta["theme_name"],
                "raw_dates": meta["raw_dates"],
                "formatted_dates": meta["formatted_dates"],
                "abbrev": meta["abbrev"],
                "subjects": subjects,
            }
        )

    themes.sort(key=lambda t: (t["theme_number"], t["folder_name"]))
    return themes


def parse_uploaded_curriculum_files(
    files: list[tuple[str, bytes]],
) -> list[dict[str, Any]]:
    """Parse uploaded .zip or multiple .docx files (including folder uploads with relative paths)."""
    grouped: dict[str, list[tuple[str, bytes]]] = {}

    for rel_name, data in files:
        norm = rel_name.replace("\\", "/").strip("/")
        base = os.path.basename(norm)
        if base.startswith("~$") or base.startswith("."):
            continue

        if base.lower().endswith(".zip"):
            with zipfile.ZipFile(io.BytesIO(data)) as zf:
                for info in zf.infolist():
                    if info.is_dir():
                        continue
                    zname = info.filename.replace("\\", "/").strip("/")
                    zbase = os.path.basename(zname)
                    if not zbase.lower().endswith(".docx") or zbase.startswith("~$") or "__MACOSX" in zname:
                        continue
                    parts = zname.split("/")
                    folder = parts[-2] if len(parts) >= 2 else os.path.splitext(base)[0]
                    grouped.setdefault(folder, []).append((zbase, zf.read(info)))
        elif base.lower().endswith(".docx"):
            parts = norm.split("/")
            folder = parts[-2] if len(parts) >= 2 else "Chủ đề tải lên"
            grouped.setdefault(folder, []).append((base, data))

    themes: list[dict[str, Any]] = []
    for folder_name, items in grouped.items():
        meta = parse_theme_folder_name(folder_name)
        subjects: dict[str, Any] = {}
        for fn, fbytes in sorted(items, key=lambda x: x[0]):
            parsed = parse_docx_bytes(fbytes, fn)
            subjects[parsed["subject_code"]] = parsed
            if meta["theme_number"] == 999 and parsed["doc_theme_number"]:
                meta["theme_number"] = parsed["doc_theme_number"]
            if folder_name == "Chủ đề tải lên" and parsed["doc_theme_name"]:
                meta["theme_name"] = parsed["doc_theme_name"]
                meta["abbrev"] = make_theme_abbrev(parsed["doc_theme_name"])
            if not meta["raw_dates"] and parsed["doc_date_raw"]:
                meta["raw_dates"] = parsed["doc_date_raw"]
                meta["formatted_dates"] = format_date_range_vn(parsed["doc_date_raw"])

        if subjects:
            themes.append(
                {
                    "id": f"theme_{meta['theme_number']}_{meta['abbrev']}_{len(themes)+1}",
                    "folder_name": folder_name,
                    "theme_number": meta["theme_number"],
                    "theme_name": meta["theme_name"],
                    "raw_dates": meta["raw_dates"],
                    "formatted_dates": meta["formatted_dates"],
                    "abbrev": meta["abbrev"],
                    "subjects": subjects,
                }
            )

    themes.sort(key=lambda t: (t["theme_number"], t["folder_name"]))
    return themes


def build_default_week_plan(
    theme: dict[str, Any] | None,
    ece_week: dict[str, Any] | None,
    week_number: int = 1,
    class_name: str = "Pori",
    teachers: str = "1. Hoàng Nhật Hà\n2. Hoàng Thị Nam\n3. Lừu Thị Trà",
    ece_vn_header: str = "ECE class with Ms. Quỳnh",
    ece_foreign_header: str = "ECE class with Mr. Max",
    ece_practice_header: str = "ECE Practice",
) -> dict[str, Any]:
    """Assemble a complete editable weekly plan structure from a theme + ECE week."""
    w = max(1, min(4, int(week_number)))
    idx1 = (w - 1) * 2
    idx2 = idx1 + 1

    def get_lesson(subj: str, idx: int) -> dict[str, Any] | None:
        if not theme:
            return None
        s = theme.get("subjects", {}).get(subj)
        if not s or not s.get("lessons"):
            return None
        lessons = s["lessons"]
        if 0 <= idx < len(lessons):
            return lessons[idx]
        return lessons[idx % len(lessons)]

    # For NTST, prefer Âm nhạc for morning (Mon) and Tạo hình for afternoon (Wed)
    ntst_a = get_lesson("NTST", idx1)
    ntst_b = get_lesson("NTST", idx2)
    ntst_morning = ntst_a
    ntst_afternoon_art = ntst_b
    if ntst_a and ntst_b:
        if "âm nhạc" in (ntst_b.get("subtype") or "").lower() and "tạo hình" in (ntst_a.get("subtype") or "").lower():
            ntst_morning = ntst_b
            ntst_afternoon_art = ntst_a

    def fmt(lesson: dict[str, Any] | None) -> str:
        return lesson["formatted"] if lesson else ""

    cxxh1 = get_lesson("CXXH", idx1)
    cxxh2 = get_lesson("CXXH", idx2)
    kh1 = get_lesson("KH", idx1)
    kh2 = get_lesson("KH", idx2)
    tcsk1 = get_lesson("TCSK", idx1)
    toan1 = get_lesson("TOAN", idx1)
    nn1 = get_lesson("NN", idx1)
    nn2 = get_lesson("NN", idx2)

    vn_days = (ece_week or {}).get("vn_teacher", {d: "" for d in DAYS})
    fg_days = (ece_week or {}).get("foreign_teacher", {d: "" for d in DAYS})

    morning_activities = {
        "mon": fmt(ntst_morning),
        "tue": fmt(kh1),
        "wed": fmt(tcsk1),
        "thu": fmt(cxxh1),
        "fri": fmt(toan1),
    }

    afternoon_activities = {
        "mon": "\n".join(x for x in [f"N1: {fmt(cxxh2)}" if cxxh2 else "", f"N2: {fmt(kh2)}" if kh2 else ""] if x),
        "tue": "\n".join(x for x in [f"N1: {fmt(kh2)}" if kh2 else "", f"N2: {fmt(cxxh2)}" if cxxh2 else ""] if x),
        "wed": "\n".join(x for x in [f"N1: {fmt(ntst_afternoon_art)}" if ntst_afternoon_art else "", f"N2: {fmt(nn1)}" if nn1 else ""] if x),
        "thu": "\n".join(x for x in [f"N1: {fmt(nn2)}" if nn2 else "", f"N2: {fmt(ntst_morning)}" if ntst_morning else ""] if x),
        "fri": "Phòng thư viện.",
    }

    playtime = {
        "mon": f"Trò chơi theo chủ đề: {theme['theme_name']}" if theme else "Trò chơi vận động",
        "tue": "Tráo thẻ",
        "wed": "Chơi tự do ở các góc",
        "thu": "Tráo thẻ",
        "fri": "Nêu gương cuối tuần\nTặng phiếu bé ngoan",
    }

    theme_name = theme["theme_name"] if theme else ""
    date_range = theme["formatted_dates"] if theme else ""
    abbrev = theme["abbrev"] if theme else "KHGD"

    return {
        "title": "KẾ HOẠCH GIẢNG DẠY",
        "week_number": w,
        "date_range": date_range,
        "theme_name": theme_name,
        "theme_abbrev": abbrev,
        "class_name": class_name,
        "teachers": teachers,
        "time_slots": {
            "welcome": "7h00 - 7h30",
            "exercise": "7h30 - 7h45",
            "breakfast": "7h45 - 8h30",
            "ece_vn": "8h30 - 9h00",
            "snack_am": "9h00 - 9h15",
            "ece_foreign": "9h15 - 9h45",
            "morning_act": "9h45 - 10h15",
            "lunch_nap": "10h15 - 13h50",
            "afternoon_meal": "13h50 - 14h30",
            "afternoon_act": "14h30 - 15h00",
            "ece_practice": "15h00 - 15h30",
            "playtime": "15h30 - 16h00",
            "snack_pm": "16h00 - 16h15",
            "dismissal": "16h15 - 17h30",
        },
        "headers": {
            "ece_vn": ece_vn_header,
            "ece_foreign": ece_foreign_header,
            "morning_act": "Hoạt động tập thể",
            "afternoon_act_mon_thu": "Hoạt động tổng hợp",
            "afternoon_act_fri": "Hoạt động tập thể",
            "ece_practice": ece_practice_header,
            "playtime": "Giờ chơi",
        },
        "ece_vn": dict(vn_days),
        "ece_foreign": dict(fg_days),
        "morning_activities": morning_activities,
        "afternoon_activities": afternoon_activities,
        "ece_practice": dict(vn_days),
        "playtime": playtime,
        "holidays": {d: False for d in DAYS},
    }
