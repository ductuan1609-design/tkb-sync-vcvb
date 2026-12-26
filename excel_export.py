"""Xuất file Excel đối chiếu (.xlsx) gồm 2 tab bằng openpyxl:
1. 'Tổng hợp tuần': 1 dòng/giáo viên kèm phân bổ rõ theo từng tên file .TKB nguồn.
2. 'Chi tiết theo TKB': 1 dòng/(Giáo viên, Tên file TKB nguồn) kèm chi tiết lớp - thứ/tiết.
"""

from __future__ import annotations

import io
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


_HEADER_FILL = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
_HEADER_FONT = Font(name="Segoe UI", size=10, bold=True, color="FFFFFF")
_TITLE_FONT = Font(name="Segoe UI", size=13, bold=True, color="1F4E78")
_SUBTITLE_FONT = Font(name="Segoe UI", size=10, italic=True, color="44546A")
_BODY_FONT = Font(name="Segoe UI", size=10, color="111111")
_BOLD_FONT = Font(name="Segoe UI", size=10, bold=True, color="111111")
_TOTAL_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
_ZEBRA_FILL = PatternFill(start_color="F7F9FC", end_color="F7F9FC", fill_type="solid")

# Bảng màu đánh dấu dạy thay / điều chỉnh giờ (đồng bộ 100% với Google Trang tính)
_ADJ_ADD_FILL = PatternFill(start_color="D9EAD3", end_color="D9EAD3", fill_type="solid")
_ADJ_ADD_FONT = Font(name="Segoe UI", size=10, bold=True, color="1E6B35")
_ADJ_DEDUCT_FILL = PatternFill(start_color="F4CCCC", end_color="F4CCCC", fill_type="solid")
_ADJ_DEDUCT_FONT = Font(name="Segoe UI", size=10, bold=True, color="A61C1C")
_ADJ_MIXED_FILL = PatternFill(start_color="FCE5CD", end_color="FCE5CD", fill_type="solid")
_ADJ_MIXED_FONT = Font(name="Segoe UI", size=10, bold=True, color="B45F06")
_LEGEND_LABEL_FONT = Font(name="Segoe UI", size=9, bold=True, italic=True, color="44546A")

_ADJ_STYLE_MAP = {
    "added": (_ADJ_ADD_FILL, _ADJ_ADD_FONT),
    "deducted": (_ADJ_DEDUCT_FILL, _ADJ_DEDUCT_FONT),
    "mixed": (_ADJ_MIXED_FILL, _ADJ_MIXED_FONT),
}

_THIN_SIDE = Side(style="thin", color="BFBFBF")
_CELL_BORDER = Border(
    left=_THIN_SIDE, right=_THIN_SIDE, top=_THIN_SIDE, bottom=_THIN_SIDE
)


def build_weekly_excel_bytes(aggregated: dict) -> bytes:
    """Tạo file .xlsx đối chiếu cho tuần đang chọn và trả về bytes để tải xuống."""
    week = aggregated["week"]
    teachers = aggregated["teachers"]
    detail_rows = aggregated["detail_rows"]
    source_slots = aggregated["source_slots"]

    wb = Workbook()

    # =========================================================================
    # TAB 1: Tổng hợp tuần
    # =========================================================================
    ws1 = wb.active
    ws1.title = "Tổng hợp tuần"

    ws1.merge_cells("A1:H1")
    ws1["A1"] = f"BẢNG TỔNG HỢP SỐ TIẾT THỰC DẠY — {week.week_header.upper()}"
    ws1["A1"].font = _TITLE_FONT
    ws1["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws1.row_dimensions[1].height = 24

    source_names = ", ".join(f"[{s.slot_label}] {s.original_filename}" for s in source_slots)
    ws1.merge_cells("A2:H2")
    ws1["A2"] = (
        f"Tháng tính giờ: {week.month_label}  |  "
        f"Từ khóa trừ SH: {', '.join(aggregated['sh_keywords'])}  |  "
        f"File nguồn: {source_names or '(Chưa có)'}"
    )
    ws1["A2"].font = _SUBTITLE_FONT
    ws1["A2"].alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws1.row_dimensions[2].height = 28

    # Dòng 3: Thanh chú thích màu cố định (đóng băng cùng tiêu đề để luôn nhìn thấy khi cuộn)
    ws1.row_dimensions[3].height = 24
    ws1["C3"] = "Chú thích màu:"
    ws1["C3"].font = _LEGEND_LABEL_FONT
    ws1["C3"].alignment = Alignment(horizontal="right", vertical="center")

    ws1["D3"] = "+ Cộng giờ (dạy thay / dạy bù)"
    ws1["D3"].fill = _ADJ_ADD_FILL
    ws1["D3"].font = _ADJ_ADD_FONT
    ws1["D3"].border = _CELL_BORDER
    ws1["D3"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    ws1.merge_cells("E3:F3")
    ws1["E3"] = "- Trừ giờ (nghỉ / nhờ dạy thay)"
    ws1["E3"].fill = _ADJ_DEDUCT_FILL
    ws1["E3"].font = _ADJ_DEDUCT_FONT
    ws1["E3"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws1["E3"].border = _CELL_BORDER
    ws1["F3"].border = _CELL_BORDER

    ws1.merge_cells("G3:H3")
    ws1["G3"] = "± Vừa cộng vừa trừ"
    ws1["G3"].fill = _ADJ_MIXED_FILL
    ws1["G3"].font = _ADJ_MIXED_FONT
    ws1["G3"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws1["G3"].border = _CELL_BORDER
    ws1["H3"].border = _CELL_BORDER

    headers1 = [
        "STT",
        "Họ tên giáo viên",
        "Môn dạy",
        "Phân bổ theo từng file TKB nguồn & điều chỉnh",
        "Tổng tiết TKB",
        "Tiết SH bị trừ",
        "Điều chỉnh (+/-)",
        "Số tiết thực dạy",
    ]
    header_row = 4
    ws1.row_dimensions[header_row].height = 26
    for col_idx, text in enumerate(headers1, start=1):
        cell = ws1.cell(row=header_row, column=col_idx, value=text)
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
        cell.border = _CELL_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    start_data_row = header_row + 1
    for idx, t in enumerate(teachers):
        r = start_data_row + idx
        vals = [
            t["stt"],
            t["teacher_name"],
            t["subjects"],
            t["breakdown_text"],
            t["total_tkb"],
            t["sh_deducted"],
            t.get("adj_net", 0),
            t["actual_taught"],
        ]
        line_count = max(1, t["breakdown_text"].count("\n") + 1)
        ws1.row_dimensions[r].height = max(20, line_count * 16 + 4)

        adj_status = t.get("adj_status", "none")
        adj_style = _ADJ_STYLE_MAP.get(adj_status)

        for col_idx, val in enumerate(vals, start=1):
            cell = ws1.cell(row=r, column=col_idx, value=val)
            cell.font = _BOLD_FONT if col_idx == 8 else _BODY_FONT
            cell.border = _CELL_BORDER
            if idx % 2 == 1:
                cell.fill = _ZEBRA_FILL
            # Tô màu nổi bật riêng 2 cột 'Điều chỉnh (+/-)' (7) và 'Số tiết thực dạy' (8)
            if adj_style is not None and col_idx in (7, 8):
                cell.fill = adj_style[0]
                cell.font = adj_style[1]
            if col_idx == 1:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx in (5, 6, 7, 8):
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "+#,##0;-#,##0;0" if col_idx == 7 else "#,##0"
            elif col_idx == 4:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    # Dòng tổng cộng
    total_row = start_data_row + len(teachers)
    ws1.row_dimensions[total_row].height = 22
    ws1.cell(row=total_row, column=1, value="").fill = _TOTAL_FILL
    ws1.cell(row=total_row, column=2, value=f"TỔNG CỘNG ({len(teachers)} giáo viên)").font = _BOLD_FONT
    ws1.cell(row=total_row, column=3, value="").fill = _TOTAL_FILL
    ws1.cell(row=total_row, column=4, value="").fill = _TOTAL_FILL
    if teachers:
        end_data_row = total_row - 1
        ws1.cell(row=total_row, column=5, value=f"=SUM(E{start_data_row}:E{end_data_row})")
        ws1.cell(row=total_row, column=6, value=f"=SUM(F{start_data_row}:F{end_data_row})")
        ws1.cell(row=total_row, column=7, value=f"=SUM(G{start_data_row}:G{end_data_row})")
        ws1.cell(row=total_row, column=8, value=f"=SUM(H{start_data_row}:H{end_data_row})")
    else:
        ws1.cell(row=total_row, column=5, value=0)
        ws1.cell(row=total_row, column=6, value=0)
        ws1.cell(row=total_row, column=7, value=0)
        ws1.cell(row=total_row, column=8, value=0)

    for col_idx in range(1, 9):
        c = ws1.cell(row=total_row, column=col_idx)
        c.fill = _TOTAL_FILL
        c.font = _BOLD_FONT
        c.border = _CELL_BORDER
        if col_idx in (5, 6, 7, 8):
            c.alignment = Alignment(horizontal="right", vertical="center")
            c.number_format = "+#,##0;-#,##0;0" if col_idx == 7 else "#,##0"
        else:
            c.alignment = Alignment(horizontal="left", vertical="center")

    widths1 = [6, 26, 18, 56, 14, 14, 15, 16]
    for col_idx, w in enumerate(widths1, start=1):
        ws1.column_dimensions[get_column_letter(col_idx)].width = w
    ws1.freeze_panes = "D5"

    # =========================================================================
    # TAB 2: Chi tiết theo TKB
    # =========================================================================
    ws2 = wb.create_sheet(title="Chi tiết theo TKB")

    ws2.merge_cells("A1:I1")
    ws2["A1"] = f"CHI TIẾT ĐỐI CHIẾU THEO TỪNG FILE .TKB NGUỒN — {week.week_header.upper()}"
    ws2["A1"].font = _TITLE_FONT
    ws2["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws2.row_dimensions[1].height = 24

    headers2 = [
        "STT",
        "Họ tên giáo viên",
        "Môn dạy",
        "Nhãn mảnh nguồn",
        "Tên file TKB nguồn",
        "Số tiết TKB",
        "Tiết SH bị trừ",
        "Thực dạy",
        "Chi tiết lớp - thứ/tiết",
    ]
    h2_row = 3
    ws2.row_dimensions[h2_row].height = 26
    for col_idx, text in enumerate(headers2, start=1):
        cell = ws2.cell(row=h2_row, column=col_idx, value=text)
        cell.font = _HEADER_FONT
        cell.fill = _HEADER_FILL
        cell.border = _CELL_BORDER
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for idx, d in enumerate(detail_rows, start=1):
        r = h2_row + idx
        vals = [
            idx,
            d["teacher_name"],
            d["subjects"],
            d["slot_label"],
            d["original_filename"],
            d["tkb_count"],
            d["sh_count"],
            d["actual_count"],
            d["schedule_detail"],
        ]
        est_lines = max(1, (len(d["schedule_detail"]) // 65) + 1)
        ws2.row_dimensions[r].height = max(20, est_lines * 15 + 4)

        for col_idx, val in enumerate(vals, start=1):
            cell = ws2.cell(row=r, column=col_idx, value=val)
            cell.font = _BOLD_FONT if col_idx == 8 else _BODY_FONT
            cell.border = _CELL_BORDER
            if idx % 2 == 0:
                cell.fill = _ZEBRA_FILL
            if col_idx in (1, 4):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx in (6, 7, 8):
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = "#,##0"
            elif col_idx in (5, 9):
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

    widths2 = [6, 26, 18, 16, 44, 12, 13, 12, 66]
    for col_idx, w in enumerate(widths2, start=1):
        ws2.column_dimensions[get_column_letter(col_idx)].width = w
    ws2.freeze_panes = "D4"

    # =========================================================================
    # TAB 3: Theo dõi dạy thay (nếu có hoặc luôn tạo sẵn để đối chiếu)
    # =========================================================================
    adj_rows = aggregated.get("adjustment_rows", [])
    if adj_rows:
        ws3 = wb.create_sheet(title="Theo dõi dạy thay")
        ws3.merge_cells("A1:J1")
        ws3["A1"] = f"DANH SÁCH DẠY THAY & ĐIỀU CHỈNH GIỜ — {week.week_header.upper()}"
        ws3["A1"].font = _TITLE_FONT
        ws3["A1"].alignment = Alignment(horizontal="left", vertical="center")
        ws3.row_dimensions[1].height = 24

        headers3 = [
            "STT",
            "Loại điều chỉnh",
            "Thời gian",
            "Lớp",
            "Môn",
            "GV nghỉ / bị trừ",
            "GV dạy thay / được cộng",
            "Số tiết",
            "Lý do / Ghi chú",
            "Nguồn nhập",
        ]
        h3_row = 3
        ws3.row_dimensions[h3_row].height = 26
        for col_idx, text in enumerate(headers3, start=1):
            cell = ws3.cell(row=h3_row, column=col_idx, value=text)
            cell.font = _HEADER_FONT
            cell.fill = _HEADER_FILL
            cell.border = _CELL_BORDER
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        for idx, a in enumerate(adj_rows, start=1):
            r = h3_row + idx
            vals = [
                idx,
                a["type_label"],
                a["time_display"],
                a["class_name"],
                a["subject_name"],
                a["absent_teacher"],
                a["sub_teacher"],
                a["periods_count"],
                a["reason"],
                a["source_note"],
            ]
            ws3.row_dimensions[r].height = 22
            for col_idx, val in enumerate(vals, start=1):
                cell = ws3.cell(row=r, column=col_idx, value=val)
                cell.font = _BOLD_FONT if col_idx == 8 else _BODY_FONT
                cell.border = _CELL_BORDER
                if idx % 2 == 0:
                    cell.fill = _ZEBRA_FILL
                if col_idx in (1, 3, 4):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                elif col_idx == 8:
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = "#,##0"
                else:
                    cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

        widths3 = [6, 22, 16, 10, 14, 24, 24, 10, 38, 28]
        for col_idx, w in enumerate(widths3, start=1):
            ws3.column_dimensions[get_column_letter(col_idx)].width = w
        ws3.freeze_panes = "A4"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
