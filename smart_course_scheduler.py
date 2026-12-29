"""Ứng dụng Smart Course Scheduler - Quản lý dữ liệu (Tuần 2), Lập lịch (Tuần 3), Tối ưu/Xuất TKB (Tuần 4) & Nhập/Xuất Excel-CSV, Kiểm thử mở rộng (Tuần 5)."""
import csv
import json
import sys
import tkinter as tk
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from tkinter import filedialog, messagebox, simpledialog, ttk
from xml.sax.saxutils import escape as xml_escape

try:
    import pymupdf
except ImportError:
    pymupdf = None

if getattr(sys, "frozen", False):
    APP_DIR = Path(sys.executable).resolve().parent
else:
    APP_DIR = Path(__file__).resolve().parent

DATA_FILE = APP_DIR / "schedule_data.json"

COURSE_COLORS = [
    "#DBEAFE",  # blue
    "#DCFCE7",  # green
    "#FEF3C7",  # amber
    "#FCE7F3",  # pink
    "#EDE9FE",  # purple
    "#FFEDD5",  # orange
    "#CCFBF1",  # teal
    "#FEE2E2",  # red
]

DAYS = [
    (2, "Thứ 2"),
    (3, "Thứ 3"),
    (4, "Thứ 4"),
    (5, "Thứ 5"),
    (6, "Thứ 6"),
    (7, "Thứ 7"),
    (8, "CN"),
]

SESSION_OPTIONS = [
    ("none", "Không ưu tiên"),
    ("morning", "Ưu tiên học sáng (tiết 1–6)"),
    ("afternoon", "Ưu tiên học chiều (tiết 7–12)"),
]


def hex_to_rgb01(hex_color):
    """Chuyển mã màu #RRGGBB sang bộ 3 số thực (0..1) cho PyMuPDF."""
    h = hex_color.lstrip("#")
    return tuple(int(h[i : i + 2], 16) / 255.0 for i in (0, 2, 4))


def meetings_conflict(m1, m2):
    """Kiểm tra hai buổi học có trùng tiết hay không (tiết kết thúc vẫn tính)."""
    if m1["day"] != m2["day"]:
        return False
    return m1["start"] <= m2["end"] and m2["start"] <= m1["end"]


def class_conflicts_with_schedule(candidate_class, current_schedule):
    """Kiểm tra một lớp học phần có trùng lịch với các lớp đã chọn hay không."""
    for _, chosen_class in current_schedule:
        for m1 in candidate_class["meetings"]:
            for m2 in chosen_class["meetings"]:
                if meetings_conflict(m1, m2):
                    return True
    return False


def class_violates_constraints(candidate_class, days_off=None, strict_teachers=None):
    """Kiểm tra lớp học phần có vi phạm ràng buộc ngày nghỉ cố định hoặc giảng viên bắt buộc không."""
    if days_off:
        for m in candidate_class["meetings"]:
            if m["day"] in days_off:
                return True
    if strict_teachers:
        if not any(m["teacher"].upper() in strict_teachers for m in candidate_class["meetings"]):
            return True
    return False


def generate_schedules(selected_courses, days_off=None, preferred_teachers=None, strict_teacher_filter=False):
    """Dùng thuật toán quay lui sinh tất cả các phương án chọn lớp hợp lệ và thỏa mãn bộ lọc cá nhân."""
    results = []
    current = []
    days_off_set = set(days_off or [])
    teacher_set = {t.strip().upper() for t in (preferred_teachers or []) if t.strip()}

    def backtrack(index):
        if index == len(selected_courses):
            results.append(list(current))
            return
        course = selected_courses[index]
        # Nếu bật lọc bắt buộc theo GV: chỉ áp dụng cho học phần có ít nhất 1 lớp của GV mong muốn
        apply_strict_teacher = False
        if strict_teacher_filter and teacher_set:
            apply_strict_teacher = any(
                any(m["teacher"].upper() in teacher_set for m in cls["meetings"])
                for cls in course["classes"]
            )

        for class_item in course["classes"]:
            if class_violates_constraints(
                class_item,
                days_off=days_off_set,
                strict_teachers=teacher_set if apply_strict_teacher else None,
            ):
                continue
            if not class_conflicts_with_schedule(class_item, current):
                current.append((course, class_item))
                backtrack(index + 1)
                current.pop()

    if selected_courses:
        backtrack(0)
    return results


def analyze_schedule(schedule):
    """Phân tích các chỉ số thống kê của một phương án thời khóa biểu."""
    by_day = {}
    morning_meetings = 0
    afternoon_meetings = 0
    early_meetings = 0
    teachers = set()

    for _, cls in schedule:
        for m in cls["meetings"]:
            by_day.setdefault(m["day"], []).append(m)
            teachers.add(m["teacher"].upper())
            if m["end"] <= 6:
                morning_meetings += 1
            elif m["start"] >= 7:
                afternoon_meetings += 1
            if m["start"] == 1:
                early_meetings += 1

    total_gaps = 0
    for day_meetings in by_day.values():
        ordered = sorted(day_meetings, key=lambda item: item["start"])
        for idx in range(len(ordered) - 1):
            gap = ordered[idx + 1]["start"] - ordered[idx]["end"] - 1
            if gap > 0:
                total_gaps += gap

    total_credits = sum(course["credits"] for course, _ in schedule)
    return {
        "study_days": len(by_day),
        "days_list": sorted(by_day.keys()),
        "total_gaps": total_gaps,
        "morning_meetings": morning_meetings,
        "afternoon_meetings": afternoon_meetings,
        "early_meetings": early_meetings,
        "total_credits": total_credits,
        "teachers": teachers,
    }


def score_schedule(schedule, preferences=None):
    """Chấm điểm phương án thời khóa biểu dựa trên các tiêu chí ưu tiên cá nhân."""
    prefs = preferences or {}
    stats = analyze_schedule(schedule)
    score = 100

    session_pref = prefs.get("session_pref", "none")
    if session_pref == "morning":
        for _, cls in schedule:
            for m in cls["meetings"]:
                score += 5 if m["end"] <= 5 else -5
    elif session_pref == "afternoon":
        for _, cls in schedule:
            for m in cls["meetings"]:
                score += 5 if m["start"] >= 6 else -5

    if prefs.get("prefer_fewer_days", True):
        score -= stats["study_days"] * 10

    if prefs.get("avoid_gaps", True):
        score -= stats["total_gaps"] * 6

    if prefs.get("avoid_early", False):
        score -= stats["early_meetings"] * 8

    preferred_teachers = {
        t.strip().upper() for t in prefs.get("preferred_teachers", []) if t.strip()
    }
    if preferred_teachers:
        for _, cls in schedule:
            if any(m["teacher"].upper() in preferred_teachers for m in cls["meetings"]):
                score += 8

    stats["score"] = score
    return score, stats


def rank_schedules(schedules, preferences=None):
    """Chấm điểm và sắp xếp danh sách phương án theo điểm giảm dần (tie-break theo ít ngày, ít tiết trống)."""
    scored = []
    for schedule in schedules:
        score, stats = score_schedule(schedule, preferences)
        scored.append((score, stats, schedule))
    scored.sort(
        key=lambda item: (
            -item[0],
            item[1]["study_days"],
            item[1]["total_gaps"],
            [cls["code"] for _, cls in item[2]],
        )
    )
    return scored


def _find_vietnamese_fonts():
    """Tìm cặp font thường/đậm hỗ trợ tiếng Việt trên hệ thống Windows."""
    fonts_dir = Path("C:/Windows/Fonts")
    candidates = [
        (fonts_dir / "arial.ttf", fonts_dir / "arialbd.ttf"),
        (fonts_dir / "segoeui.ttf", fonts_dir / "segoeuib.ttf"),
        (fonts_dir / "times.ttf", fonts_dir / "timesbd.ttf"),
    ]
    for regular, bold in candidates:
        if regular.exists() and bold.exists():
            return str(regular), str(bold)
    return None, None


def _build_timetable_pdf_doc(schedule, title="THỜI KHÓA BIỂU CÁ NHÂN", subtitle=""):
    """Dựng tài liệu PDF trang A4 ngang biểu diễn lưới thời khóa biểu bằng PyMuPDF."""
    if pymupdf is None:
        raise RuntimeError("Thư viện pymupdf chưa được cài đặt để xuất PDF/PNG.")

    doc = pymupdf.open()
    page = doc.new_page(width=842, height=595)  # A4 ngang
    reg_font_path, bold_font_path = _find_vietnamese_fonts()
    font_reg = "FReg" if reg_font_path else "helv"
    font_bold = "FBold" if bold_font_path else "hebo"
    if reg_font_path:
        page.insert_font(fontname=font_reg, fontfile=reg_font_path)
        page.insert_font(fontname=font_bold, fontfile=bold_font_path)

    stats = analyze_schedule(schedule)
    classes_str = ", ".join(cls["code"] for _, cls in schedule)
    summary_line = (
        subtitle
        or f"Số học phần: {len(schedule)} | Tổng tín chỉ: {stats['total_credits']} | "
        f"Số ngày học: {stats['study_days']} | Tiết trống: {stats['total_gaps']} | Lớp: {classes_str}"
    )

    margin_x = 32
    page.insert_textbox(
        pymupdf.Rect(margin_x, 20, 842 - margin_x, 48),
        title,
        fontsize=16,
        fontname=font_bold,
        color=hex_to_rgb01("#0F172A"),
        align=pymupdf.TEXT_ALIGN_CENTER,
    )
    page.insert_textbox(
        pymupdf.Rect(margin_x, 46, 842 - margin_x, 68),
        summary_line,
        fontsize=9.5,
        fontname=font_reg,
        color=hex_to_rgb01("#334155"),
        align=pymupdf.TEXT_ALIGN_CENTER,
    )

    grid_top = 74
    grid_bottom = 565
    grid_left = margin_x
    grid_right = 842 - margin_x
    period_col_w = 48
    day_col_w = (grid_right - grid_left - period_col_w) / len(DAYS)

    max_end = max((m["end"] for _, cls in schedule for m in cls["meetings"]), default=0)
    max_period = max(12, max_end)
    header_h = 28
    row_h = (grid_bottom - grid_top - header_h) / max_period

    border_color = hex_to_rgb01("#94A3B8")
    header_bg = hex_to_rgb01("#E2E8F0")
    period_bg = hex_to_rgb01("#F1F5F9")

    # Vẽ hàng tiêu đề Thứ
    r_corner = pymupdf.Rect(grid_left, grid_top, grid_left + period_col_w, grid_top + header_h)
    page.draw_rect(r_corner, color=border_color, fill=header_bg, width=0.7)
    page.insert_textbox(
        pymupdf.Rect(r_corner.x0, r_corner.y0 + 7, r_corner.x1, r_corner.y1),
        "Tiết",
        fontsize=9.5,
        fontname=font_bold,
        align=pymupdf.TEXT_ALIGN_CENTER,
    )

    for idx, (_, day_label) in enumerate(DAYS):
        x0 = grid_left + period_col_w + idx * day_col_w
        rect = pymupdf.Rect(x0, grid_top, x0 + day_col_w, grid_top + header_h)
        page.draw_rect(rect, color=border_color, fill=header_bg, width=0.7)
        page.insert_textbox(
            pymupdf.Rect(rect.x0, rect.y0 + 7, rect.x1, rect.y1),
            day_label,
            fontsize=9.5,
            fontname=font_bold,
            align=pymupdf.TEXT_ALIGN_CENTER,
        )

    # Vẽ lưới ô trống và cột tiết
    for p in range(1, max_period + 1):
        y0 = grid_top + header_h + (p - 1) * row_h
        p_rect = pymupdf.Rect(grid_left, y0, grid_left + period_col_w, y0 + row_h)
        page.draw_rect(p_rect, color=border_color, fill=period_bg, width=0.6)
        page.insert_textbox(
            pymupdf.Rect(p_rect.x0, p_rect.y0 + row_h / 2 - 6, p_rect.x1, p_rect.y1),
            str(p),
            fontsize=9,
            fontname=font_bold,
            align=pymupdf.TEXT_ALIGN_CENTER,
        )
        for idx in range(len(DAYS)):
            x0 = grid_left + period_col_w + idx * day_col_w
            c_rect = pymupdf.Rect(x0, y0, x0 + day_col_w, y0 + row_h)
            page.draw_rect(c_rect, color=hex_to_rgb01("#CBD5E1"), fill=(1, 1, 1), width=0.5)

    # Vẽ các thẻ buổi học gộp ô
    for course_idx, (course, cls) in enumerate(schedule):
        fill_rgb = hex_to_rgb01(COURSE_COLORS[course_idx % len(COURSE_COLORS)])
        for m in cls["meetings"]:
            col_idx = m["day"] - 2
            if not (0 <= col_idx < len(DAYS)):
                continue
            x0 = grid_left + period_col_w + col_idx * day_col_w + 1.5
            x1 = x0 + day_col_w - 3.0
            y0 = grid_top + header_h + (m["start"] - 1) * row_h + 1.5
            y1 = grid_top + header_h + m["end"] * row_h - 1.5
            card_rect = pymupdf.Rect(x0, y0, x1, y1)
            page.draw_rect(card_rect, color=hex_to_rgb01("#475569"), fill=fill_rgb, width=0.9)

            text = f"{cls['code']}\n{course['name']}\nGV: {m['teacher']} (Tiết {m['start']}-{m['end']})"
            pad_top = max(4, (card_rect.height - 38) / 2)
            page.insert_textbox(
                pymupdf.Rect(card_rect.x0 + 4, card_rect.y0 + pad_top, card_rect.x1 - 4, card_rect.y1 - 2),
                text,
                fontsize=8.5,
                fontname=font_bold,
                color=hex_to_rgb01("#0F172A"),
                align=pymupdf.TEXT_ALIGN_CENTER,
            )

    return doc


def export_timetable_pdf(schedule, filepath, title="THỜI KHÓA BIỂU CÁ NHÂN", subtitle=""):
    """Xuất thời khóa biểu ra file PDF."""
    out_path = Path(filepath)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc = _build_timetable_pdf_doc(schedule, title=title, subtitle=subtitle)
    try:
        doc.subset_fonts()
        doc.save(str(out_path), garbage=4, deflate=True)
    finally:
        doc.close()
    return out_path


def export_timetable_png(schedule, filepath, title="THỜI KHÓA BIỂU CÁ NHÂN", subtitle="", dpi=200):
    """Xuất thời khóa biểu ra file ảnh PNG độ phân giải cao."""
    out_path = Path(filepath)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc = _build_timetable_pdf_doc(schedule, title=title, subtitle=subtitle)
    try:
        pix = doc[0].get_pixmap(dpi=dpi)
        pix.save(str(out_path))
    finally:
        doc.close()
    return out_path


def summarize_dataset(courses):
    """Thống kê tổng số học phần, lớp học phần, buổi học và tổng tín chỉ của bộ dữ liệu."""
    num_courses = len(courses)
    num_classes = sum(len(c.get("classes", [])) for c in courses)
    num_meetings = sum(
        len(cls.get("meetings", []))
        for c in courses
        for cls in c.get("classes", [])
    )
    total_credits = sum(int(c.get("credits", 0)) for c in courses)
    combinations = 1 if courses else 0
    for c in courses:
        combinations *= len(c.get("classes", []))
    return {
        "courses": num_courses,
        "classes": num_classes,
        "meetings": num_meetings,
        "total_credits": total_credits,
        "combinations": combinations,
    }


def _validate_positive_int(raw_val, field_label, context=""):
    prefix = f"{context}: " if context else ""
    try:
        val = int(float(str(raw_val).strip()))
        if val <= 0:
            raise ValueError
        return val
    except (ValueError, TypeError):
        raise ValueError(f"{prefix}{field_label} phải là số nguyên lớn hơn 0.")


def _validate_meeting_fields(day_raw, start_raw, end_raw, teacher_raw, context=""):
    prefix = f"{context}: " if context else ""
    try:
        day = int(float(str(day_raw).strip()))
        start = int(float(str(start_raw).strip()))
        end = int(float(str(end_raw).strip()))
    except (ValueError, TypeError):
        raise ValueError(f"{prefix}Thứ và tiết học phải là số nguyên hợp lệ.")
    if not (2 <= day <= 8 and start > 0 and end >= start):
        raise ValueError(
            f"{prefix}Thứ phải từ 2 đến 8, tiết bắt đầu > 0 và không vượt tiết kết thúc."
        )
    teacher = str(teacher_raw or "").strip()
    if not teacher:
        raise ValueError(f"{prefix}Giảng viên không được để trống.")
    return {"day": day, "start": start, "end": end, "teacher": teacher}


def merge_courses(existing_courses, imported_courses, replace=False):
    """Thay thế hoặc gộp danh sách học phần mới vào danh sách hiện có theo mã học phần."""
    if replace:
        return [json.loads(json.dumps(c)) for c in imported_courses]

    merged = [json.loads(json.dumps(c)) for c in existing_courses]
    by_code = {c["code"]: c for c in merged}
    for imp_course in imported_courses:
        code = imp_course["code"]
        if code not in by_code:
            clone = json.loads(json.dumps(imp_course))
            merged.append(clone)
            by_code[code] = clone
        else:
            target = by_code[code]
            target["name"] = imp_course["name"]
            target["credits"] = imp_course["credits"]
            cls_by_code = {cls["code"]: cls for cls in target["classes"]}
            for imp_cls in imp_course.get("classes", []):
                if imp_cls["code"] not in cls_by_code:
                    cls_clone = json.loads(json.dumps(imp_cls))
                    target["classes"].append(cls_clone)
                    cls_by_code[imp_cls["code"]] = cls_clone
                else:
                    cls_by_code[imp_cls["code"]]["meetings"] = json.loads(
                        json.dumps(imp_cls.get("meetings", []))
                    )
    return merged


CSV_COLUMNS = [
    "MaHP",
    "TenHP",
    "SoTinChi",
    "MaLop",
    "Thu",
    "TietBatDau",
    "TietKetThuc",
    "GiangVien",
]


def export_courses_csv(courses, filepath):
    """Xuất danh sách học phần - lớp - buổi học ra file CSV (UTF-8 BOM để mở đúng tiếng Việt trong Excel)."""
    out_path = Path(filepath)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with out_path.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(CSV_COLUMNS)
        for course in courses:
            classes = course.get("classes", [])
            if not classes:
                writer.writerow([course["code"], course["name"], course["credits"], "", "", "", "", ""])
                continue
            for cls in classes:
                meetings = cls.get("meetings", [])
                if not meetings:
                    writer.writerow([
                        course["code"],
                        course["name"],
                        course["credits"],
                        cls["code"],
                        "",
                        "",
                        "",
                        "",
                    ])
                    continue
                for m in meetings:
                    writer.writerow([
                        course["code"],
                        course["name"],
                        course["credits"],
                        cls["code"],
                        m["day"],
                        m["start"],
                        m["end"],
                        m["teacher"],
                    ])
    return out_path


def _build_courses_from_flat_rows(rows):
    """Dựng cấu trúc phân cấp courses từ danh sách dòng phẳng (dùng chung cho CSV và Excel 1 sheet)."""
    courses = []
    course_map = {}
    class_map = {}

    for line_no, row in rows:
        ctx = f"Dòng {line_no}"
        code = str(row.get("MaHP", "")).strip().upper()
        name = str(row.get("TenHP", "")).strip()
        credits_raw = str(row.get("SoTinChi", "")).strip()
        if not code and not name and not credits_raw:
            continue
        if not code or not name:
            raise ValueError(f"{ctx}: Mã học phần (MaHP) và Tên học phần (TenHP) không được để trống.")
        credits = _validate_positive_int(credits_raw, "Số tín chỉ (SoTinChi)", ctx)

        if code not in course_map:
            course_obj = {"code": code, "name": name, "credits": credits, "classes": []}
            courses.append(course_obj)
            course_map[code] = course_obj
            class_map[code] = {}
        else:
            course_obj = course_map[code]

        cls_code = str(row.get("MaLop", "")).strip().upper()
        if not cls_code:
            continue

        if cls_code not in class_map[code]:
            cls_obj = {"code": cls_code, "meetings": []}
            course_obj["classes"].append(cls_obj)
            class_map[code][cls_code] = cls_obj
        else:
            cls_obj = class_map[code][cls_code]

        day_raw = str(row.get("Thu", "")).strip()
        start_raw = str(row.get("TietBatDau", "")).strip()
        end_raw = str(row.get("TietKetThuc", "")).strip()
        teacher_raw = str(row.get("GiangVien", "")).strip()
        if any([day_raw, start_raw, end_raw, teacher_raw]):
            meeting = _validate_meeting_fields(day_raw, start_raw, end_raw, teacher_raw, ctx)
            if meeting not in cls_obj["meetings"]:
                cls_obj["meetings"].append(meeting)

    if not courses:
        raise ValueError("File dữ liệu không chứa học phần hợp lệ nào.")
    return courses


def import_courses_csv(filepath):
    """Đọc và kiểm tra hợp lệ danh sách học phần từ file CSV."""
    in_path = Path(filepath)
    with in_path.open("r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        if not reader.fieldnames:
            raise ValueError("File CSV trống hoặc thiếu dòng tiêu đề cột.")
        headers = {h.strip() for h in reader.fieldnames if h}
        required = {"MaHP", "TenHP", "SoTinChi"}
        if not required.issubset(headers):
            raise ValueError(
                f"File CSV thiếu cột bắt buộc ({', '.join(sorted(required))}). "
                f"Định dạng chuẩn: {', '.join(CSV_COLUMNS)}."
            )
        rows = []
        for idx, raw_row in enumerate(reader, start=2):
            cleaned = {(k.strip() if k else ""): (v or "").strip() for k, v in raw_row.items()}
            rows.append((idx, cleaned))
    return _build_courses_from_flat_rows(rows)


def _col_letters(col_idx):
    """Chuyển chỉ số cột 1-based sang ký tự cột Excel (1 -> A, 2 -> B, ...)."""
    result = ""
    while col_idx > 0:
        col_idx, rem = divmod(col_idx - 1, 26)
        result = chr(65 + rem) + result
    return result


def _col_index_from_ref(cell_ref):
    """Lấy chỉ số cột 0-based từ tọa độ ô Excel (VD: 'C12' -> 2)."""
    letters = "".join(ch for ch in cell_ref if ch.isalpha()).upper()
    if not letters:
        return None
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch) - 64)
    return idx - 1


def _build_xlsx_sheet_xml(headers, rows, col_widths):
    """Sinh nội dung XML cho một worksheet chuẩn OpenXML."""
    cols_xml = "".join(
        f'<col min="{i}" max="{i}" width="{w}" customWidth="1"/>'
        for i, w in enumerate(col_widths, start=1)
    )
    rows_xml = []
    all_rows = [headers] + rows
    for r_idx, row_vals in enumerate(all_rows, start=1):
        is_header = r_idx == 1
        ht = "23" if is_header else "19"
        cells_xml = []
        for c_idx, val in enumerate(row_vals, start=1):
            ref = f"{_col_letters(c_idx)}{r_idx}"
            style = "1" if is_header else ("3" if isinstance(val, int) else "2")
            if isinstance(val, int) and not is_header:
                cells_xml.append(f'<c r="{ref}" s="{style}" t="n"><v>{val}</v></c>')
            else:
                text = xml_escape(str(val if val is not None else ""))
                cells_xml.append(
                    f'<c r="{ref}" s="{style}" t="inlineStr"><is><t>{text}</t></is></c>'
                )
        rows_xml.append(
            f'<row r="{r_idx}" ht="{ht}" customHeight="1">{"".join(cells_xml)}</row>'
        )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f"<cols>{cols_xml}</cols>"
        f'<sheetData>{"".join(rows_xml)}</sheetData>'
        "</worksheet>"
    )


def export_courses_xlsx(courses, filepath):
    """Xuất danh sách học phần ra file Excel .xlsx 3 sheet (HocPhan, LopHocPhan, BuoiHoc) tương thích chuẩn Tuần 1."""
    out_path = Path(filepath)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    hp_rows = []
    lop_rows = []
    buoi_rows = []
    for course in courses:
        hp_rows.append([course["code"], course["name"], int(course["credits"])])
        for cls in course.get("classes", []):
            lop_rows.append([cls["code"], course["code"]])
            for m in cls.get("meetings", []):
                buoi_rows.append([
                    cls["code"],
                    int(m["day"]),
                    int(m["start"]),
                    int(m["end"]),
                    m["teacher"],
                ])

    sheet1 = _build_xlsx_sheet_xml(["MaHP", "TenHP", "SoTinChi"], hp_rows, [14, 30, 12])
    sheet2 = _build_xlsx_sheet_xml(["MaLop", "MaHP"], lop_rows, [18, 15])
    sheet3 = _build_xlsx_sheet_xml(
        ["MaLop", "Thu", "TietBatDau", "TietKetThuc", "GiangVien"],
        buoi_rows,
        [18, 10, 14, 14, 16],
    )

    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/worksheets/sheet2.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/worksheets/sheet3.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        "</Types>"
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        "<sheets>"
        '<sheet name="HocPhan" sheetId="1" r:id="rId1"/>'
        '<sheet name="LopHocPhan" sheetId="2" r:id="rId2"/>'
        '<sheet name="BuoiHoc" sheetId="3" r:id="rId3"/>'
        "</sheets>"
        "</workbook>"
    )
    workbook_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet3.xml"/>'
        '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        "</Relationships>"
    )
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="2">'
        '<font><sz val="11"/><name val="Arial"/></font>'
        '<font><b/><sz val="11"/><color rgb="FF0F172A"/><name val="Arial"/></font>'
        "</fonts>"
        '<fills count="3">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/></patternFill></fill>'
        "</fills>"
        '<borders count="2">'
        "<border><left/><right/><top/><bottom/><diagonal/></border>"
        '<border>'
        '<left style="thin"><color rgb="FFCBD5E1"/></left>'
        '<right style="thin"><color rgb="FFCBD5E1"/></right>'
        '<top style="thin"><color rgb="FFCBD5E1"/></top>'
        '<bottom style="thin"><color rgb="FFCBD5E1"/></bottom>'
        "<diagonal/>"
        "</border>"
        "</borders>"
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="4">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment vertical="center"/></xf>'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>'
        "</cellXfs>"
        "</styleSheet>"
    )

    with zipfile.ZipFile(out_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        zf.writestr("xl/styles.xml", styles_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet1)
        zf.writestr("xl/worksheets/sheet2.xml", sheet2)
        zf.writestr("xl/worksheets/sheet3.xml", sheet3)
    return out_path


def _read_xlsx_sheets(filepath):
    """Đọc toàn bộ các sheet của file .xlsx thành dict {sheet_name: [(row_no, {header: val}), ...]}."""
    ns_main = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    ns_rel = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    in_path = Path(filepath)

    try:
        zf = zipfile.ZipFile(in_path, "r")
    except (zipfile.BadZipFile, OSError) as err:
        raise ValueError(f"Không thể đọc file Excel (.xlsx): {err}")

    with zf:
        shared_strings = []
        if "xl/sharedStrings.xml" in zf.namelist():
            sst_root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in sst_root.findall(f"{ns_main}si"):
                parts = [t.text or "" for t in si.iter(f"{ns_main}t")]
                shared_strings.append("".join(parts))

        rels_map = {}
        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        for rel in rels_root:
            rid = rel.attrib.get("Id", "")
            target = rel.attrib.get("Target", "").lstrip("/")
            if not target.startswith("xl/"):
                target = f"xl/{target}"
            rels_map[rid] = target

        wb_root = ET.fromstring(zf.read("xl/workbook.xml"))
        sheets_data = {}
        for sheet_el in wb_root.iter(f"{ns_main}sheet"):
            name = sheet_el.attrib.get("name", "")
            rid = sheet_el.attrib.get(f"{ns_rel}id", "")
            sheet_path = rels_map.get(rid)
            if not sheet_path or sheet_path not in zf.namelist():
                continue

            ws_root = ET.fromstring(zf.read(sheet_path))
            parsed_rows = []
            for r_idx, row_el in enumerate(ws_root.iter(f"{ns_main}row"), start=1):
                row_num = int(row_el.attrib.get("r", r_idx))
                cells = {}
                next_col = 0
                for c_el in row_el.findall(f"{ns_main}c"):
                    col_idx = _col_index_from_ref(c_el.attrib.get("r", ""))
                    if col_idx is None:
                        col_idx = next_col
                    next_col = col_idx + 1

                    c_type = c_el.attrib.get("t", "")
                    val = ""
                    if c_type == "inlineStr":
                        val = "".join(t.text or "" for t in c_el.iter(f"{ns_main}t"))
                    else:
                        v_el = c_el.find(f"{ns_main}v")
                        raw_v = v_el.text if (v_el is not None and v_el.text is not None) else ""
                        if c_type == "s":
                            s_idx = int(raw_v) if raw_v.isdigit() else -1
                            val = shared_strings[s_idx] if 0 <= s_idx < len(shared_strings) else ""
                        else:
                            val = raw_v
                    cells[col_idx] = str(val).strip()
                parsed_rows.append((row_num, cells))

            if not parsed_rows:
                sheets_data[name] = []
                continue

            _, header_cells = parsed_rows[0]
            headers = {col: h for col, h in header_cells.items() if h}
            dict_rows = []
            for row_num, cells in parsed_rows[1:]:
                row_dict = {h: cells.get(col, "") for col, h in headers.items()}
                if any(row_dict.values()):
                    dict_rows.append((row_num, row_dict))
            sheets_data[name] = dict_rows

    return sheets_data


def import_courses_xlsx(filepath):
    """Đọc danh sách học phần từ file Excel .xlsx (hỗ trợ cả cấu trúc 3 sheet chuẩn Tuần 1 và 1 sheet phẳng)."""
    sheets = _read_xlsx_sheets(filepath)
    if {"HocPhan", "LopHocPhan", "BuoiHoc"}.issubset(sheets.keys()):
        courses = []
        course_map = {}
        for row_no, row in sheets["HocPhan"]:
            ctx = f"Sheet HocPhan dòng {row_no}"
            code = row.get("MaHP", "").strip().upper()
            name = row.get("TenHP", "").strip()
            if not code or not name:
                raise ValueError(f"{ctx}: Mã học phần và tên học phần không được để trống.")
            if code in course_map:
                raise ValueError(f"{ctx}: Mã học phần '{code}' bị trùng lặp.")
            credits = _validate_positive_int(row.get("SoTinChi", ""), "Số tín chỉ", ctx)
            c_obj = {"code": code, "name": name, "credits": credits, "classes": []}
            courses.append(c_obj)
            course_map[code] = c_obj

        class_lookup = {}
        for row_no, row in sheets["LopHocPhan"]:
            ctx = f"Sheet LopHocPhan dòng {row_no}"
            cls_code = row.get("MaLop", "").strip().upper()
            hp_code = row.get("MaHP", "").strip().upper()
            if not cls_code or not hp_code:
                raise ValueError(f"{ctx}: Mã lớp và mã học phần không được để trống.")
            if hp_code not in course_map:
                raise ValueError(f"{ctx}: Mã học phần '{hp_code}' chưa được khai báo ở sheet HocPhan.")
            if cls_code in class_lookup:
                raise ValueError(f"{ctx}: Mã lớp '{cls_code}' bị trùng lặp.")
            cls_obj = {"code": cls_code, "meetings": []}
            course_map[hp_code]["classes"].append(cls_obj)
            class_lookup[cls_code] = cls_obj

        for row_no, row in sheets["BuoiHoc"]:
            ctx = f"Sheet BuoiHoc dòng {row_no}"
            cls_code = row.get("MaLop", "").strip().upper()
            if not cls_code:
                raise ValueError(f"{ctx}: Mã lớp không được để trống.")
            if cls_code not in class_lookup:
                raise ValueError(f"{ctx}: Mã lớp '{cls_code}' chưa được khai báo ở sheet LopHocPhan.")
            meeting = _validate_meeting_fields(
                row.get("Thu", ""),
                row.get("TietBatDau", ""),
                row.get("TietKetThuc", ""),
                row.get("GiangVien", ""),
                ctx,
            )
            class_lookup[cls_code]["meetings"].append(meeting)

        if not courses:
            raise ValueError("Sheet HocPhan không có dữ liệu học phần nào.")
        return courses

    # Fallback: đọc sheet đầu tiên theo bảng phẳng giống CSV
    first_rows = next(iter(sheets.values()), [])
    if not first_rows:
        raise ValueError(
            "File Excel không đúng định dạng. Cần 3 sheet (HocPhan, LopHocPhan, BuoiHoc) hoặc bảng phẳng đủ cột MaHP, TenHP, SoTinChi."
        )
    return _build_courses_from_flat_rows(first_rows)


class SchedulerApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Smart Course Scheduler")
        self.geometry("1220x740")
        self.minsize(1020, 640)

        self.data = self.load_data()
        self.selected_course = None
        self.selected_class = None

        self.course_vars = {}
        self.day_off_vars = {}
        self.ranked_schedules = []  # Danh sách (score, stats, schedule)
        self.current_schedule_idx = 0
        self.selected_saved_idx = None

        self.create_layout()
        self.refresh_courses()
        self.refresh_saved_schedules_list()

    def load_data(self):
        if DATA_FILE.exists():
            try:
                loaded = json.loads(DATA_FILE.read_text(encoding="utf-8"))
                loaded.setdefault("courses", [])
                loaded.setdefault("saved_schedules", [])
                return loaded
            except (json.JSONDecodeError, OSError):
                pass
        return {"courses": [], "saved_schedules": []}

    def save_data(self):
        DATA_FILE.write_text(
            json.dumps(self.data, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )

    def create_layout(self):
        title = ttk.Label(
            self,
            text="SMART COURSE SCHEDULER",
            font=("Arial", 18, "bold"),
        )
        title.pack(pady=(10, 2))
        ttk.Label(
            self,
            text="Quản lý dữ liệu, tối ưu hóa xếp hạng lịch học và lưu/xuất thời khóa biểu cá nhân",
        ).pack(pady=(0, 6))

        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=12, pady=(0, 12))

        # Tab 1: Quản lý dữ liệu & Nhập/Xuất Excel-CSV (Tuần 2 + Tuần 5)
        data_tab = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(data_tab, text="1. Quản lý dữ liệu")
        data_tab.columnconfigure((0, 1, 2), weight=1)
        data_tab.rowconfigure(1, weight=1)

        io_bar = ttk.LabelFrame(data_tab, text="Nhập / Xuất danh mục học phần (Excel / CSV)", padding=(10, 6))
        io_bar.grid(row=0, column=0, columnspan=3, sticky="ew", pady=(0, 10))
        self.dataset_summary_label = ttk.Label(
            io_bar,
            text="",
            foreground="#0F766E",
            font=("Arial", 9, "bold"),
        )
        self.dataset_summary_label.pack(side="left")

        ttk.Button(
            io_bar,
            text="Xuất CSV (.csv)",
            command=lambda: self.export_course_catalog("csv"),
        ).pack(side="right", padx=(4, 0))
        ttk.Button(
            io_bar,
            text="Xuất Excel (.xlsx)",
            command=lambda: self.export_course_catalog("xlsx"),
        ).pack(side="right", padx=4)
        ttk.Button(
            io_bar,
            text="Nhập CSV (.csv)",
            command=lambda: self.import_course_catalog("csv"),
        ).pack(side="right", padx=4)
        ttk.Button(
            io_bar,
            text="Nhập Excel (.xlsx)",
            command=lambda: self.import_course_catalog("xlsx"),
        ).pack(side="right", padx=(0, 4))

        self.course_frame = self.create_panel(data_tab, "1. Học phần")
        self.course_frame.grid(row=1, column=0, sticky="nsew", padx=(0, 8))

        self.class_frame = self.create_panel(data_tab, "2. Lớp học phần")
        self.class_frame.grid(row=1, column=1, sticky="nsew", padx=4)

        self.meeting_frame = self.create_panel(data_tab, "3. Buổi học")
        self.meeting_frame.grid(row=1, column=2, sticky="nsew", padx=(8, 0))

        self.create_course_panel()
        self.create_class_panel()
        self.create_meeting_panel()

        # Tab 2: Lập & Tối ưu thời khóa biểu (Tuần 3 + Tuần 4)
        schedule_tab = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(schedule_tab, text="2. Lập & Tối ưu TKB")
        self.create_schedule_tab(schedule_tab)

        # Tab 3: Thời khóa biểu đã lưu & Chỉnh sửa (Tuần 4)
        saved_tab = ttk.Frame(self.notebook, padding=10)
        self.notebook.add(saved_tab, text="3. TKB đã lưu & Xuất file")
        self.create_saved_tab(saved_tab)

    def create_panel(self, parent, title):
        panel = ttk.LabelFrame(parent, text=title, padding=10)
        panel.columnconfigure(0, weight=1)
        panel.rowconfigure(0, weight=1)
        return panel

    def create_tree(self, parent, columns, headings):
        tree = ttk.Treeview(parent, columns=columns, show="headings", selectmode="browse")
        for column, heading in zip(columns, headings):
            tree.heading(column, text=heading)
            tree.column(column, width=100, anchor="center")
        scrollbar = ttk.Scrollbar(parent, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=scrollbar.set)
        return tree, scrollbar

    # ---- Tab 1: Quản lý dữ liệu ----

    def create_course_panel(self):
        self.course_tree, scroll = self.create_tree(
            self.course_frame,
            ("code", "name", "credits"),
            ("Mã HP", "Tên học phần", "Tín chỉ"),
        )
        self.course_tree.column("name", width=160, anchor="w")
        self.course_tree.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns")
        self.course_tree.bind("<<TreeviewSelect>>", self.on_course_selected)

        buttons = ttk.Frame(self.course_frame)
        buttons.grid(row=1, column=0, columnspan=2, pady=(10, 0))
        ttk.Button(buttons, text="Thêm", command=self.add_course).pack(side="left", padx=3)
        ttk.Button(buttons, text="Sửa", command=self.edit_course).pack(side="left", padx=3)
        ttk.Button(buttons, text="Xóa", command=self.delete_course).pack(side="left", padx=3)

    def create_class_panel(self):
        self.class_tree, scroll = self.create_tree(
            self.class_frame,
            ("code",),
            ("Mã lớp",),
        )
        self.class_tree.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns")
        self.class_tree.bind("<<TreeviewSelect>>", self.on_class_selected)

        buttons = ttk.Frame(self.class_frame)
        buttons.grid(row=1, column=0, columnspan=2, pady=(10, 0))
        ttk.Button(buttons, text="Thêm lớp", command=self.add_class).pack(side="left", padx=3)
        ttk.Button(buttons, text="Sửa", command=self.edit_class).pack(side="left", padx=3)
        ttk.Button(buttons, text="Xóa", command=self.delete_class).pack(side="left", padx=3)

    def create_meeting_panel(self):
        self.meeting_tree, scroll = self.create_tree(
            self.meeting_frame,
            ("day", "start", "end", "teacher"),
            ("Thứ", "Từ tiết", "Đến tiết", "Giảng viên"),
        )
        self.meeting_tree.column("teacher", width=110, anchor="w")
        self.meeting_tree.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns")

        buttons = ttk.Frame(self.meeting_frame)
        buttons.grid(row=1, column=0, columnspan=2, pady=(10, 0))
        ttk.Button(buttons, text="Thêm buổi", command=self.add_meeting).pack(side="left", padx=3)
        ttk.Button(buttons, text="Sửa", command=self.edit_meeting).pack(side="left", padx=3)
        ttk.Button(buttons, text="Xóa", command=self.delete_meeting).pack(side="left", padx=3)

    def selected_course_data(self):
        for course in self.data["courses"]:
            if course["code"] == self.selected_course:
                return course
        return None

    def selected_class_data(self):
        course = self.selected_course_data()
        if course:
            for class_item in course["classes"]:
                if class_item["code"] == self.selected_class:
                    return class_item
        return None

    def refresh_courses(self):
        self.course_tree.delete(*self.course_tree.get_children())
        for course in self.data["courses"]:
            self.course_tree.insert(
                "",
                "end",
                iid=course["code"],
                values=(course["code"], course["name"], course["credits"]),
            )
        self.selected_course = None
        self.selected_class = None
        self.refresh_classes()
        self.refresh_meetings()
        self.refresh_course_checklist()
        self.update_dataset_summary_label()

    def update_dataset_summary_label(self):
        if hasattr(self, "dataset_summary_label"):
            info = summarize_dataset(self.data["courses"])
            self.dataset_summary_label.config(
                text=(
                    f"Tổng quan: {info['courses']} học phần ({info['total_credits']} TC)  |  "
                    f"{info['classes']} lớp học phần  |  {info['meetings']} buổi học"
                )
            )

    def import_course_catalog(self, fmt):
        if fmt == "xlsx":
            filetypes = [("Excel Workbook", "*.xlsx")]
            title = "Chọn file Excel (.xlsx) chứa danh sách học phần"
        else:
            filetypes = [("CSV UTF-8", "*.csv")]
            title = "Chọn file CSV (.csv) chứa danh sách học phần"

        filepath = filedialog.askopenfilename(parent=self, title=title, filetypes=filetypes)
        if not filepath:
            return
        try:
            imported = (
                import_courses_xlsx(filepath)
                if fmt == "xlsx"
                else import_courses_csv(filepath)
            )
        except Exception as err:
            messagebox.showerror("Lỗi nhập dữ liệu", str(err), parent=self)
            return

        replace_mode = False
        if self.data["courses"]:
            choice = messagebox.askyesnocancel(
                "Chế độ nhập dữ liệu",
                f"Đọc thành công {len(imported)} học phần từ file.\n\n"
                "• Chọn Yes để GỘP / CẬP NHẬT vào danh sách hiện tại.\n"
                "• Chọn No để THAY THẾ toàn bộ danh sách học phần cũ.\n"
                "• Chọn Cancel để hủy thao tác.",
                parent=self,
            )
            if choice is None:
                return
            replace_mode = not choice

        self.data["courses"] = merge_courses(
            self.data["courses"], imported, replace=replace_mode
        )
        self.save_data()
        self.refresh_courses()
        self.refresh_saved_schedules_list()
        info = summarize_dataset(self.data["courses"])
        messagebox.showinfo(
            "Nhập dữ liệu thành công",
            f"Hệ thống hiện có {info['courses']} học phần, {info['classes']} lớp học phần và {info['meetings']} buổi học.",
            parent=self,
        )

    def export_course_catalog(self, fmt):
        if not self.data["courses"]:
            messagebox.showinfo("Chưa có dữ liệu", "Danh sách học phần đang trống.", parent=self)
            return
        if fmt == "xlsx":
            ext, filetypes, default_name = ".xlsx", [("Excel Workbook", "*.xlsx")], "danh_muc_hoc_phan.xlsx"
        else:
            ext, filetypes, default_name = ".csv", [("CSV UTF-8", "*.csv")], "danh_muc_hoc_phan.csv"

        filepath = filedialog.asksaveasfilename(
            parent=self,
            title="Lưu danh sách học phần",
            initialfile=default_name,
            defaultextension=ext,
            filetypes=filetypes,
        )
        if not filepath:
            return
        try:
            if fmt == "xlsx":
                export_courses_xlsx(self.data["courses"], filepath)
            else:
                export_courses_csv(self.data["courses"], filepath)
            messagebox.showinfo(
                "Xuất dữ liệu thành công",
                f"Đã xuất danh sách học phần ra file:\n{filepath}",
                parent=self,
            )
        except Exception as err:
            messagebox.showerror("Lỗi xuất dữ liệu", str(err), parent=self)

    def refresh_classes(self):
        self.class_tree.delete(*self.class_tree.get_children())
        course = self.selected_course_data()
        if course:
            for class_item in course["classes"]:
                self.class_tree.insert(
                    "", "end", iid=class_item["code"], values=(class_item["code"],)
                )
        self.selected_class = None
        self.refresh_meetings()
        self.update_dataset_summary_label()

    def refresh_meetings(self):
        self.meeting_tree.delete(*self.meeting_tree.get_children())
        class_item = self.selected_class_data()
        if class_item:
            for index, meeting in enumerate(class_item["meetings"]):
                self.meeting_tree.insert(
                    "",
                    "end",
                    iid=str(index),
                    values=(
                        meeting["day"],
                        meeting["start"],
                        meeting["end"],
                        meeting["teacher"],
                    ),
                )
        self.update_dataset_summary_label()

    def on_course_selected(self, _event):
        selected = self.course_tree.selection()
        if selected:
            self.selected_course = selected[0]
            self.refresh_classes()

    def on_class_selected(self, _event):
        selected = self.class_tree.selection()
        if selected:
            self.selected_class = selected[0]
            self.refresh_meetings()

    def add_course(self):
        self.course_form("Thêm học phần")

    def edit_course(self):
        course = self.selected_course_data()
        if not course:
            return self.require_selection("học phần")
        self.course_form("Sửa học phần", course)

    def course_form(self, title, course=None):
        fields = [
            ("Mã học phần", "code"),
            ("Tên học phần", "name"),
            ("Số tín chỉ", "credits"),
        ]
        self.open_form(title, fields, course, self.save_course)

    def save_course(self, values, existing):
        code, name, credits = values["code"].upper(), values["name"], values["credits"]
        if not code or not name:
            raise ValueError("Mã học phần và tên học phần không được để trống.")
        try:
            credits = int(credits)
            if credits <= 0:
                raise ValueError
        except ValueError:
            raise ValueError("Số tín chỉ phải là số nguyên lớn hơn 0.")
        if any(item["code"] == code and item is not existing for item in self.data["courses"]):
            raise ValueError("Mã học phần đã tồn tại.")
        new_value = {"code": code, "name": name, "credits": credits, "classes": []}
        if existing:
            index = self.data["courses"].index(existing)
            new_value["classes"] = existing["classes"]
            self.data["courses"][index] = new_value
        else:
            self.data["courses"].append(new_value)
        self.save_data()
        self.refresh_courses()

    def delete_course(self):
        course = self.selected_course_data()
        if not course:
            return self.require_selection("học phần")
        if messagebox.askyesno(
            "Xóa học phần", f"Xóa {course['code']} và toàn bộ lớp thuộc học phần này?"
        ):
            self.data["courses"].remove(course)
            self.save_data()
            self.refresh_courses()

    def add_class(self):
        if not self.selected_course_data():
            return self.require_selection("học phần trước")
        self.class_form("Thêm lớp học phần")

    def edit_class(self):
        class_item = self.selected_class_data()
        if not class_item:
            return self.require_selection("lớp học phần")
        self.class_form("Sửa lớp học phần", class_item)

    def class_form(self, title, class_item=None):
        self.open_form(title, [("Mã lớp", "code")], class_item, self.save_class)

    def save_class(self, values, existing):
        course = self.selected_course_data()
        code = values["code"].upper()
        if not code:
            raise ValueError("Mã lớp không được để trống.")
        if any(item["code"] == code and item is not existing for item in course["classes"]):
            raise ValueError("Mã lớp đã tồn tại trong học phần này.")
        new_value = {
            "code": code,
            "meetings": existing["meetings"] if existing else [],
        }
        if existing:
            course["classes"][course["classes"].index(existing)] = new_value
        else:
            course["classes"].append(new_value)
        self.save_data()
        self.refresh_classes()

    def delete_class(self):
        course, class_item = self.selected_course_data(), self.selected_class_data()
        if not class_item:
            return self.require_selection("lớp học phần")
        if messagebox.askyesno(
            "Xóa lớp", f"Xóa lớp {class_item['code']} và các buổi học của lớp?"
        ):
            course["classes"].remove(class_item)
            self.save_data()
            self.refresh_classes()

    def add_meeting(self):
        if not self.selected_class_data():
            return self.require_selection("lớp học phần trước")
        self.meeting_form("Thêm buổi học")

    def edit_meeting(self):
        selected = self.meeting_tree.selection()
        if not selected:
            return self.require_selection("buổi học")
        meeting = self.selected_class_data()["meetings"][int(selected[0])]
        self.meeting_form("Sửa buổi học", meeting)

    def meeting_form(self, title, meeting=None):
        fields = [
            ("Thứ (2-8)", "day"),
            ("Tiết bắt đầu", "start"),
            ("Tiết kết thúc", "end"),
            ("Giảng viên", "teacher"),
        ]
        self.open_form(title, fields, meeting, self.save_meeting)

    def save_meeting(self, values, existing):
        try:
            day, start, end = (
                int(values["day"]),
                int(values["start"]),
                int(values["end"]),
            )
            if not (2 <= day <= 8 and start > 0 and end >= start):
                raise ValueError
        except ValueError:
            raise ValueError(
                "Thứ phải từ 2 đến 8. Tiết bắt đầu phải lớn hơn 0 và không vượt tiết kết thúc."
            )
        teacher = values["teacher"].strip()
        if not teacher:
            raise ValueError("Tên hoặc mã giảng viên không được để trống.")
        new_value = {"day": day, "start": start, "end": end, "teacher": teacher}
        meetings = self.selected_class_data()["meetings"]
        if existing:
            meetings[meetings.index(existing)] = new_value
        else:
            meetings.append(new_value)
        self.save_data()
        self.refresh_meetings()

    def delete_meeting(self):
        selected = self.meeting_tree.selection()
        if not selected:
            return self.require_selection("buổi học")
        meetings = self.selected_class_data()["meetings"]
        if messagebox.askyesno("Xóa buổi học", "Xóa buổi học đang chọn?"):
            meetings.pop(int(selected[0]))
            self.save_data()
            self.refresh_meetings()

    def require_selection(self, item):
        messagebox.showinfo("Chưa chọn dữ liệu", f"Hãy chọn {item}.")

    def open_form(self, title, fields, values, on_save):
        window = tk.Toplevel(self)
        window.title(title)
        window.resizable(False, False)
        window.transient(self)
        window.grab_set()

        entries = {}
        for row, (label, key) in enumerate(fields):
            ttk.Label(window, text=label).grid(
                row=row, column=0, padx=12, pady=7, sticky="w"
            )
            entry = ttk.Entry(window, width=34)
            entry.grid(row=row, column=1, padx=(0, 12), pady=7)
            entry.insert(0, "" if not values else str(values.get(key, "")))
            entries[key] = entry

        def submit():
            try:
                on_save(
                    {key: entry.get().strip() for key, entry in entries.items()},
                    values,
                )
            except ValueError as error:
                messagebox.showerror("Dữ liệu chưa hợp lệ", str(error), parent=window)
                return
            window.destroy()

        ttk.Button(window, text="Lưu", command=submit).grid(
            row=len(fields), column=0, columnspan=2, pady=(8, 12)
        )
        entries[fields[0][1]].focus_set()

    # ---- Tab 2: Chọn học phần, đặt tiêu chí ưu tiên/ràng buộc & xếp hạng lịch (Tuần 3 + Tuần 4) ----

    def create_schedule_tab(self, parent):
        parent.columnconfigure(0, weight=0, minsize=335)
        parent.columnconfigure(1, weight=1)
        parent.rowconfigure(0, weight=1)

        left_col = ttk.Frame(parent)
        left_col.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        left_col.columnconfigure(0, weight=1)
        left_col.rowconfigure(0, weight=1)

        # Khung 1: Chọn học phần đăng ký (có thanh cuộn cho bộ dữ liệu lớn)
        course_box = ttk.LabelFrame(left_col, text="1. Chọn học phần đăng ký", padding=8)
        course_box.grid(row=0, column=0, sticky="nsew", pady=(0, 8))
        course_box.columnconfigure(0, weight=1)
        course_box.rowconfigure(0, weight=1)

        checklist_container = ttk.Frame(course_box)
        checklist_container.grid(row=0, column=0, sticky="nsew")
        checklist_container.columnconfigure(0, weight=1)
        checklist_container.rowconfigure(0, weight=1)

        self.checklist_canvas = tk.Canvas(
            checklist_container, highlightthickness=0, height=160
        )
        checklist_scroll = ttk.Scrollbar(
            checklist_container, orient="vertical", command=self.checklist_canvas.yview
        )
        self.checklist_frame = ttk.Frame(self.checklist_canvas)
        self.checklist_frame.bind(
            "<Configure>",
            lambda _e: self.checklist_canvas.configure(
                scrollregion=self.checklist_canvas.bbox("all")
            ),
        )
        self._checklist_win = self.checklist_canvas.create_window(
            (0, 0), window=self.checklist_frame, anchor="nw"
        )
        self.checklist_canvas.bind(
            "<Configure>",
            lambda e: self.checklist_canvas.itemconfigure(
                self._checklist_win, width=e.width
            ),
        )
        self.checklist_canvas.configure(yscrollcommand=checklist_scroll.set)
        self.checklist_canvas.grid(row=0, column=0, sticky="nsew")
        checklist_scroll.grid(row=0, column=1, sticky="ns")

        self.credit_summary_label = ttk.Label(course_box, text="Tổng tín chỉ đã chọn: 0")
        self.credit_summary_label.grid(row=1, column=0, sticky="w", pady=(6, 4))

        select_btns = ttk.Frame(course_box)
        select_btns.grid(row=2, column=0, sticky="ew")
        ttk.Button(
            select_btns, text="Chọn tất cả", command=lambda: self.set_all_courses(True)
        ).pack(side="left", expand=True, fill="x", padx=(0, 4))
        ttk.Button(
            select_btns, text="Bỏ chọn", command=lambda: self.set_all_courses(False)
        ).pack(side="left", expand=True, fill="x", padx=(4, 0))

        # Khung 2: Ưu tiên cá nhân & Bộ lọc ràng buộc (Tuần 4)
        pref_box = ttk.LabelFrame(left_col, text="2. Ưu tiên & Ràng buộc cá nhân", padding=8)
        pref_box.grid(row=1, column=0, sticky="ew", pady=(0, 8))
        pref_box.columnconfigure(1, weight=1)

        ttk.Label(pref_box, text="Buổi học:").grid(row=0, column=0, sticky="w", pady=2)
        self.session_pref_combo = ttk.Combobox(
            pref_box,
            state="readonly",
            values=[label for _, label in SESSION_OPTIONS],
        )
        self.session_pref_combo.current(0)
        self.session_pref_combo.grid(row=0, column=1, sticky="ew", padx=(6, 0), pady=2)

        self.prefer_fewer_days_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            pref_box,
            text="Ưu tiên ít ngày đến trường (-10đ/ngày)",
            variable=self.prefer_fewer_days_var,
        ).grid(row=1, column=0, columnspan=2, sticky="w", pady=1)

        self.avoid_gaps_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            pref_box,
            text="Hạn chế tiết trống giữa giờ (-6đ/tiết)",
            variable=self.avoid_gaps_var,
        ).grid(row=2, column=0, columnspan=2, sticky="w", pady=1)

        self.avoid_early_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            pref_box,
            text="Tránh học quá sớm tiết 1 (-8đ/buổi)",
            variable=self.avoid_early_var,
        ).grid(row=3, column=0, columnspan=2, sticky="w", pady=1)

        ttk.Label(pref_box, text="Ngày nghỉ cố định:").grid(
            row=4, column=0, columnspan=2, sticky="w", pady=(5, 2)
        )
        days_frame = ttk.Frame(pref_box)
        days_frame.grid(row=5, column=0, columnspan=2, sticky="w", pady=(0, 4))
        for day_num, day_short in [(2, "T2"), (3, "T3"), (4, "T4"), (5, "T5"), (6, "T6"), (7, "T7"), (8, "CN")]:
            var = tk.BooleanVar(value=False)
            self.day_off_vars[day_num] = var
            ttk.Checkbutton(days_frame, text=day_short, variable=var).pack(
                side="left", padx=(0, 4)
            )

        ttk.Label(pref_box, text="GV ưu tiên (VD: GV01, GV03):").grid(
            row=6, column=0, columnspan=2, sticky="w", pady=(4, 2)
        )
        self.preferred_teachers_entry = ttk.Entry(pref_box)
        self.preferred_teachers_entry.grid(row=7, column=0, columnspan=2, sticky="ew")

        self.strict_teacher_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            pref_box,
            text="Chỉ lấy lớp của GV đã nhập (nếu môn có)",
            variable=self.strict_teacher_var,
        ).grid(row=8, column=0, columnspan=2, sticky="w", pady=(2, 0))

        ttk.Button(
            left_col,
            text="Tạo & Xếp hạng thời khóa biểu",
            command=self.build_schedules,
        ).grid(row=2, column=0, sticky="ew")

        # Khung phải: Kết quả xếp hạng & lưới thời khóa biểu
        right = ttk.LabelFrame(parent, text="Kết quả thời khóa biểu (đã xếp hạng tối ưu)", padding=10)
        right.grid(row=0, column=1, sticky="nsew")
        right.columnconfigure(0, weight=1)
        right.rowconfigure(3, weight=1)

        nav = ttk.Frame(right)
        nav.grid(row=0, column=0, sticky="ew", pady=(0, 4))
        self.schedule_info_label = ttk.Label(
            nav,
            text="Chọn học phần, tiêu chí ưu tiên và bấm 'Tạo & Xếp hạng thời khóa biểu'",
            font=("Arial", 10, "bold"),
        )
        self.schedule_info_label.pack(side="left")

        self.export_pdf_btn = ttk.Button(
            nav, text="Xuất PDF", command=self.export_current_pdf, state="disabled"
        )
        self.export_pdf_btn.pack(side="right", padx=(4, 0))
        self.export_png_btn = ttk.Button(
            nav, text="Xuất ảnh PNG", command=self.export_current_png, state="disabled"
        )
        self.export_png_btn.pack(side="right", padx=(4, 0))
        self.save_sched_btn = ttk.Button(
            nav, text="Lưu TKB", command=self.save_current_schedule, state="disabled"
        )
        self.save_sched_btn.pack(side="right", padx=(4, 8))

        self.next_btn = ttk.Button(
            nav, text="Sau ▶", command=self.next_schedule, state="disabled"
        )
        self.next_btn.pack(side="right", padx=(4, 0))
        self.prev_btn = ttk.Button(
            nav, text="◀ Trước", command=self.prev_schedule, state="disabled"
        )
        self.prev_btn.pack(side="right")

        self.selected_classes_label = ttk.Label(right, text="", foreground="#1E293B")
        self.selected_classes_label.grid(row=1, column=0, sticky="w", pady=(0, 2))

        self.metrics_label = ttk.Label(right, text="", foreground="#0F766E", font=("Arial", 9, "bold"))
        self.metrics_label.grid(row=2, column=0, sticky="w", pady=(0, 6))

        self.grid_frame = tk.Frame(right, bg="#CBD5E1", bd=1, relief="solid")
        self.grid_frame.grid(row=3, column=0, sticky="nsew")
        self.render_timetable_into(self.grid_frame, [])

    def get_current_preferences(self):
        combo_idx = max(0, self.session_pref_combo.current())
        session_key = SESSION_OPTIONS[combo_idx][0]
        raw_teachers = self.preferred_teachers_entry.get().replace(";", ",")
        teachers = [t.strip() for t in raw_teachers.split(",") if t.strip()]
        days_off = [day for day, var in self.day_off_vars.items() if var.get()]
        return {
            "session_pref": session_key,
            "prefer_fewer_days": self.prefer_fewer_days_var.get(),
            "avoid_gaps": self.avoid_gaps_var.get(),
            "avoid_early": self.avoid_early_var.get(),
            "preferred_teachers": teachers,
            "strict_teacher_filter": self.strict_teacher_var.get(),
            "days_off": days_off,
        }

    def refresh_course_checklist(self):
        previous = {code: var.get() for code, var in self.course_vars.items()}
        for widget in self.checklist_frame.winfo_children():
            widget.destroy()
        self.course_vars.clear()

        for course in self.data["courses"]:
            code = course["code"]
            var = tk.BooleanVar(value=previous.get(code, True))
            self.course_vars[code] = var
            text = f"{code} - {course['name']} ({course['credits']} TC)"
            cb = ttk.Checkbutton(
                self.checklist_frame,
                text=text,
                variable=var,
                command=self.update_credit_summary,
            )
            cb.pack(anchor="w", pady=2)
        self.update_credit_summary()

    def update_credit_summary(self):
        total = sum(
            c["credits"]
            for c in self.data["courses"]
            if self.course_vars.get(c["code"], tk.BooleanVar(value=False)).get()
        )
        self.credit_summary_label.config(text=f"Tổng tín chỉ đã chọn: {total}")

    def set_all_courses(self, checked):
        for var in self.course_vars.values():
            var.set(checked)
        self.update_credit_summary()

    def build_schedules(self):
        selected = [
            c
            for c in self.data["courses"]
            if self.course_vars.get(c["code"]) and self.course_vars[c["code"]].get()
        ]
        if not selected:
            messagebox.showinfo(
                "Chưa chọn học phần", "Hãy chọn ít nhất một học phần để lập lịch."
            )
            return

        empty_courses = [c["code"] for c in selected if not c["classes"]]
        if empty_courses:
            messagebox.showwarning(
                "Thiếu lớp học phần",
                f"Các học phần sau chưa có lớp học phần: {', '.join(empty_courses)}.",
            )
            return

        prefs = self.get_current_preferences()
        raw_schedules = generate_schedules(
            selected,
            days_off=prefs["days_off"],
            preferred_teachers=prefs["preferred_teachers"],
            strict_teacher_filter=prefs["strict_teacher_filter"],
        )
        self.ranked_schedules = rank_schedules(raw_schedules, prefs)
        self.current_schedule_idx = 0

        if not self.ranked_schedules:
            self.schedule_info_label.config(
                text="Phương án: 0 / 0 (Không có lịch thỏa mãn)"
            )
            self.selected_classes_label.config(text="")
            self.metrics_label.config(text="")
            for btn in (
                self.prev_btn,
                self.next_btn,
                self.save_sched_btn,
                self.export_png_btn,
                self.export_pdf_btn,
            ):
                btn.config(state="disabled")
            self.render_timetable_into(self.grid_frame, [])
            messagebox.showinfo(
                "Không tìm thấy lịch",
                "Không có phương án thời khóa biểu nào không trùng tiết và thỏa mãn ràng buộc ngày nghỉ/giảng viên đã chọn.",
            )
            return

        self.save_sched_btn.config(state="normal")
        self.export_png_btn.config(state="normal")
        self.export_pdf_btn.config(state="normal")
        self.show_current_schedule()

    def show_current_schedule(self):
        total = len(self.ranked_schedules)
        idx = self.current_schedule_idx
        score, stats, schedule = self.ranked_schedules[idx]
        self.schedule_info_label.config(
            text=f"Hạng #{idx + 1} / {total}  —  Điểm tối ưu: {score}"
        )
        classes_text = ", ".join(cls["code"] for _, cls in schedule)
        self.selected_classes_label.config(text=f"Các lớp đã chọn: {classes_text}")
        self.metrics_label.config(
            text=(
                f"Số ngày đến trường: {stats['study_days']} ngày  |  "
                f"Tiết trống giữa giờ: {stats['total_gaps']} tiết  |  "
                f"Buổi sáng: {stats['morning_meetings']}  |  Buổi chiều: {stats['afternoon_meetings']}"
            )
        )
        self.prev_btn.config(state="normal" if idx > 0 else "disabled")
        self.next_btn.config(state="normal" if idx < total - 1 else "disabled")
        self.render_timetable_into(self.grid_frame, schedule)

    def prev_schedule(self):
        if self.current_schedule_idx > 0:
            self.current_schedule_idx -= 1
            self.show_current_schedule()

    def next_schedule(self):
        if self.current_schedule_idx < len(self.ranked_schedules) - 1:
            self.current_schedule_idx += 1
            self.show_current_schedule()

    def save_current_schedule(self):
        if not self.ranked_schedules:
            return
        score, stats, schedule = self.ranked_schedules[self.current_schedule_idx]
        default_name = f"Phương án #{self.current_schedule_idx + 1} ({stats['study_days']} ngày, {score}đ)"
        name = simpledialog.askstring(
            "Lưu thời khóa biểu",
            "Nhập tên gợi nhớ cho thời khóa biểu này:",
            initialvalue=default_name,
            parent=self,
        )
        if not name or not name.strip():
            return
        entry = {
            "name": name.strip(),
            "items": [
                {"course_code": course["code"], "class_code": cls["code"]}
                for course, cls in schedule
            ],
        }
        self.data.setdefault("saved_schedules", []).append(entry)
        self.save_data()
        self.refresh_saved_schedules_list(select_index=len(self.data["saved_schedules"]) - 1)
        messagebox.showinfo(
            "Đã lưu",
            f"Đã lưu '{entry['name']}' vào mục '3. TKB đã lưu & Xuất file'.",
        )

    def export_current_png(self):
        if not self.ranked_schedules:
            return
        score, _, schedule = self.ranked_schedules[self.current_schedule_idx]
        self._prompt_and_export(
            schedule,
            mode="png",
            default_name=f"tkb_hang_{self.current_schedule_idx + 1}.png",
            title=f"THỜI KHÓA BIỂU CÁ NHÂN (Hạng #{self.current_schedule_idx + 1} - {score} điểm)",
        )

    def export_current_pdf(self):
        if not self.ranked_schedules:
            return
        score, _, schedule = self.ranked_schedules[self.current_schedule_idx]
        self._prompt_and_export(
            schedule,
            mode="pdf",
            default_name=f"tkb_hang_{self.current_schedule_idx + 1}.pdf",
            title=f"THỜI KHÓA BIỂU CÁ NHÂN (Hạng #{self.current_schedule_idx + 1} - {score} điểm)",
        )

    def _prompt_and_export(self, schedule, mode, default_name, title):
        if mode == "pdf":
            filetypes = [("PDF files", "*.pdf")]
            ext = ".pdf"
        else:
            filetypes = [("PNG image", "*.png")]
            ext = ".png"

        filepath = filedialog.asksaveasfilename(
            parent=self,
            title="Chọn nơi lưu file thời khóa biểu",
            initialfile=default_name,
            defaultextension=ext,
            filetypes=filetypes,
        )
        if not filepath:
            return
        try:
            if mode == "pdf":
                export_timetable_pdf(schedule, filepath, title=title)
            else:
                export_timetable_png(schedule, filepath, title=title)
            messagebox.showinfo("Xuất file thành công", f"Đã lưu thời khóa biểu tại:\n{filepath}")
        except Exception as error:
            messagebox.showerror("Lỗi xuất file", str(error))

    # ---- Tab 3: Quản lý, chỉnh sửa & xuất thời khóa biểu đã lưu (Tuần 4) ----

    def create_saved_tab(self, parent):
        parent.columnconfigure(0, weight=0, minsize=340)
        parent.columnconfigure(1, weight=1)
        parent.rowconfigure(0, weight=1)

        left = ttk.LabelFrame(parent, text="Danh sách thời khóa biểu đã lưu", padding=10)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 10))
        left.columnconfigure(0, weight=1)
        left.rowconfigure(0, weight=1)

        self.saved_tree, scroll = self.create_tree(
            left,
            ("name", "courses", "days"),
            ("Tên TKB", "Số môn", "Ngày học"),
        )
        self.saved_tree.column("name", width=180, anchor="w")
        self.saved_tree.column("courses", width=60, anchor="center")
        self.saved_tree.column("days", width=65, anchor="center")
        self.saved_tree.grid(row=0, column=0, sticky="nsew")
        scroll.grid(row=0, column=1, sticky="ns")
        self.saved_tree.bind("<<TreeviewSelect>>", self.on_saved_selected)

        btns_row1 = ttk.Frame(left)
        btns_row1.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(10, 4))
        ttk.Button(btns_row1, text="Đổi tên", command=self.rename_saved_schedule).pack(
            side="left", expand=True, fill="x", padx=(0, 3)
        )
        ttk.Button(
            btns_row1, text="Chỉnh sửa lớp", command=self.edit_saved_schedule_classes
        ).pack(side="left", expand=True, fill="x", padx=3)
        ttk.Button(btns_row1, text="Xóa", command=self.delete_saved_schedule).pack(
            side="left", expand=True, fill="x", padx=(3, 0)
        )

        btns_row2 = ttk.Frame(left)
        btns_row2.grid(row=2, column=0, columnspan=2, sticky="ew")
        ttk.Button(
            btns_row2, text="Xuất ảnh PNG", command=lambda: self.export_saved("png")
        ).pack(side="left", expand=True, fill="x", padx=(0, 4))
        ttk.Button(
            btns_row2, text="Xuất PDF", command=lambda: self.export_saved("pdf")
        ).pack(side="left", expand=True, fill="x", padx=(4, 0))

        right = ttk.LabelFrame(parent, text="Chi tiết thời khóa biểu đã lưu", padding=10)
        right.grid(row=0, column=1, sticky="nsew")
        right.columnconfigure(0, weight=1)
        right.rowconfigure(2, weight=1)

        self.saved_title_label = ttk.Label(
            right,
            text="Chọn một thời khóa biểu đã lưu ở danh sách bên trái để xem hoặc chỉnh sửa",
            font=("Arial", 10, "bold"),
        )
        self.saved_title_label.grid(row=0, column=0, sticky="w", pady=(0, 4))

        self.saved_detail_label = ttk.Label(right, text="", foreground="#334155")
        self.saved_detail_label.grid(row=1, column=0, sticky="w", pady=(0, 8))

        self.saved_grid_frame = tk.Frame(right, bg="#CBD5E1", bd=1, relief="solid")
        self.saved_grid_frame.grid(row=2, column=0, sticky="nsew")
        self.render_timetable_into(self.saved_grid_frame, [])

    def resolve_saved_schedule(self, saved_entry):
        """Ánh xạ dữ liệu lưu (course_code, class_code) sang danh sách (course, class_item) hiện tại."""
        course_map = {c["code"]: c for c in self.data["courses"]}
        schedule = []
        for item in saved_entry.get("items", []):
            course = course_map.get(item["course_code"])
            if not course:
                continue
            cls = next(
                (c for c in course["classes"] if c["code"] == item["class_code"]),
                None,
            )
            if cls:
                schedule.append((course, cls))
        return schedule

    def refresh_saved_schedules_list(self, select_index=None):
        self.saved_tree.delete(*self.saved_tree.get_children())
        saved_list = self.data.get("saved_schedules", [])
        for idx, entry in enumerate(saved_list):
            schedule = self.resolve_saved_schedule(entry)
            stats = analyze_schedule(schedule)
            self.saved_tree.insert(
                "",
                "end",
                iid=str(idx),
                values=(entry["name"], len(schedule), f"{stats['study_days']} ngày"),
            )

        if select_index is not None and 0 <= select_index < len(saved_list):
            iid = str(select_index)
            self.saved_tree.selection_set(iid)
            self.selected_saved_idx = select_index
            self.show_selected_saved_schedule()
        elif saved_list and self.selected_saved_idx is not None and self.selected_saved_idx < len(saved_list):
            iid = str(self.selected_saved_idx)
            self.saved_tree.selection_set(iid)
            self.show_selected_saved_schedule()
        else:
            self.selected_saved_idx = None
            self.saved_title_label.config(
                text="Chọn một thời khóa biểu đã lưu ở danh sách bên trái để xem hoặc chỉnh sửa"
            )
            self.saved_detail_label.config(text="")
            self.render_timetable_into(self.saved_grid_frame, [])

    def on_saved_selected(self, _event):
        selected = self.saved_tree.selection()
        if selected:
            self.selected_saved_idx = int(selected[0])
            self.show_selected_saved_schedule()

    def show_selected_saved_schedule(self):
        if self.selected_saved_idx is None:
            return
        entry = self.data["saved_schedules"][self.selected_saved_idx]
        schedule = self.resolve_saved_schedule(entry)
        stats = analyze_schedule(schedule)
        classes_text = ", ".join(cls["code"] for _, cls in schedule)
        self.saved_title_label.config(text=f"{entry['name']}")
        self.saved_detail_label.config(
            text=(
                f"Tổng tín chỉ: {stats['total_credits']} TC  |  "
                f"Số ngày học: {stats['study_days']} ngày  |  "
                f"Tiết trống: {stats['total_gaps']}  |  Lớp: {classes_text}"
            )
        )
        self.render_timetable_into(self.saved_grid_frame, schedule)

    def rename_saved_schedule(self):
        if self.selected_saved_idx is None:
            return self.require_selection("thời khóa biểu đã lưu")
        entry = self.data["saved_schedules"][self.selected_saved_idx]
        new_name = simpledialog.askstring(
            "Đổi tên thời khóa biểu",
            "Nhập tên mới:",
            initialvalue=entry["name"],
            parent=self,
        )
        if new_name and new_name.strip():
            entry["name"] = new_name.strip()
            self.save_data()
            self.refresh_saved_schedules_list(select_index=self.selected_saved_idx)

    def edit_saved_schedule_classes(self):
        """Mở hộp thoại cho phép đổi lớp học phần của từng môn trong thời khóa biểu đã lưu (có kiểm tra trùng lịch)."""
        if self.selected_saved_idx is None:
            return self.require_selection("thời khóa biểu đã lưu")
        entry = self.data["saved_schedules"][self.selected_saved_idx]
        schedule = self.resolve_saved_schedule(entry)
        if not schedule:
            messagebox.showwarning("Dữ liệu trống", "Thời khóa biểu này không còn học phần hợp lệ.")
            return

        dialog = tk.Toplevel(self)
        dialog.title(f"Chỉnh sửa lớp - {entry['name']}")
        dialog.resizable(False, False)
        dialog.transient(self)
        dialog.grab_set()

        ttk.Label(
            dialog,
            text="Chọn lớp học phần mới cho từng môn (hệ thống sẽ kiểm tra trùng lịch trước khi lưu):",
            font=("Arial", 9, "bold"),
        ).grid(row=0, column=0, columnspan=2, padx=14, pady=(12, 8), sticky="w")

        combos = {}
        for row_idx, (course, current_cls) in enumerate(schedule, start=1):
            ttk.Label(dialog, text=f"{course['code']} - {course['name']}:").grid(
                row=row_idx, column=0, padx=14, pady=5, sticky="w"
            )
            options = []
            current_opt_idx = 0
            for idx_c, cls_item in enumerate(course["classes"]):
                meetings_desc = "; ".join(
                    f"T{m['day']}({m['start']}-{m['end']}, {m['teacher']})"
                    for m in cls_item["meetings"]
                )
                options.append(f"{cls_item['code']} | {meetings_desc}")
                if cls_item["code"] == current_cls["code"]:
                    current_opt_idx = idx_c
            cb = ttk.Combobox(dialog, state="readonly", values=options, width=42)
            cb.current(current_opt_idx)
            cb.grid(row=row_idx, column=1, padx=(0, 14), pady=5)
            combos[course["code"]] = (course, cb)

        def save_changes():
            chosen_schedule = []
            for course, cb in combos.values():
                selected_cls = course["classes"][cb.current()]
                if class_conflicts_with_schedule(selected_cls, chosen_schedule):
                    messagebox.showerror(
                        "Trùng lịch học",
                        f"Lớp {selected_cls['code']} ({course['name']}) bị trùng tiết với một lớp khác đã chọn!",
                        parent=dialog,
                    )
                    return
                chosen_schedule.append((course, selected_cls))

            entry["items"] = [
                {"course_code": course["code"], "class_code": cls["code"]}
                for course, cls in chosen_schedule
            ]
            self.save_data()
            self.refresh_saved_schedules_list(select_index=self.selected_saved_idx)
            dialog.destroy()

        ttk.Button(dialog, text="Lưu thay đổi", command=save_changes).grid(
            row=len(schedule) + 1, column=0, columnspan=2, pady=(10, 14)
        )

    def delete_saved_schedule(self):
        if self.selected_saved_idx is None:
            return self.require_selection("thời khóa biểu đã lưu")
        entry = self.data["saved_schedules"][self.selected_saved_idx]
        if messagebox.askyesno("Xóa thời khóa biểu", f"Xóa '{entry['name']}' khỏi danh sách đã lưu?"):
            self.data["saved_schedules"].pop(self.selected_saved_idx)
            self.selected_saved_idx = None
            self.save_data()
            self.refresh_saved_schedules_list()

    def export_saved(self, mode):
        if self.selected_saved_idx is None:
            return self.require_selection("thời khóa biểu đã lưu")
        entry = self.data["saved_schedules"][self.selected_saved_idx]
        schedule = self.resolve_saved_schedule(entry)
        safe_slug = "".join(ch if ch.isalnum() else "_" for ch in entry["name"]).strip("_") or "tkb_da_luu"
        self._prompt_and_export(
            schedule,
            mode=mode,
            default_name=f"{safe_slug}.{mode}",
            title=f"THỜI KHÓA BIỂU: {entry['name'].upper()}",
        )

    # ---- Vẽ lưới thời khóa biểu dùng chung cho Tab 2 và Tab 3 ----

    def render_timetable_into(self, target_frame, schedule):
        for widget in target_frame.winfo_children():
            widget.destroy()

        max_end = max(
            (m["end"] for _, cls in schedule for m in cls["meetings"]),
            default=0,
        )
        max_period = max(12, max_end)

        target_frame.columnconfigure(0, weight=0, minsize=46)
        for col in range(1, len(DAYS) + 1):
            target_frame.columnconfigure(col, weight=1, uniform="day")
        target_frame.rowconfigure(0, weight=0, minsize=28)
        for row in range(1, max_period + 1):
            target_frame.rowconfigure(row, weight=1, minsize=34)

        tk.Label(
            target_frame, text="Tiết", bg="#E2E8F0", font=("Arial", 9, "bold")
        ).grid(row=0, column=0, sticky="nsew", padx=1, pady=1)
        for col, (_, label) in enumerate(DAYS, start=1):
            tk.Label(
                target_frame, text=label, bg="#E2E8F0", font=("Arial", 9, "bold")
            ).grid(row=0, column=col, sticky="nsew", padx=1, pady=1)

        occupied = set()
        for idx, (course, cls) in enumerate(schedule):
            color = COURSE_COLORS[idx % len(COURSE_COLORS)]
            for m in cls["meetings"]:
                day_col = m["day"] - 1
                if not (1 <= day_col <= len(DAYS)):
                    continue
                for p in range(m["start"], m["end"] + 1):
                    occupied.add((p, day_col))
                card = tk.Label(
                    target_frame,
                    text=f"{cls['code']}\n{course['name']}\n{m['teacher']}",
                    bg=color,
                    fg="#0F172A",
                    font=("Arial", 8, "bold"),
                    justify="center",
                    wraplength=105,
                    bd=1,
                    relief="solid",
                )
                card.grid(
                    row=m["start"],
                    column=day_col,
                    rowspan=m["end"] - m["start"] + 1,
                    sticky="nsew",
                    padx=1,
                    pady=1,
                )

        for period in range(1, max_period + 1):
            tk.Label(
                target_frame, text=str(period), bg="#F1F5F9", font=("Arial", 9, "bold")
            ).grid(row=period, column=0, sticky="nsew", padx=1, pady=1)
            for col in range(1, len(DAYS) + 1):
                if (period, col) not in occupied:
                    tk.Label(target_frame, text="", bg="#FFFFFF").grid(
                        row=period, column=col, sticky="nsew", padx=1, pady=1
                    )


if __name__ == "__main__":
    SchedulerApp().mainloop()
