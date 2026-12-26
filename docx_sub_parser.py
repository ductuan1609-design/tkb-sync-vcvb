"""Bộ đọc file phân công dạy thay định dạng Word (.docx) của trường.

Không cần cài thêm thư viện ngoài (dùng zipfile + xml.etree.ElementTree chuẩn của Python):
- Hỗ trợ đọc cả bảng Buổi Sáng và Buổi Chiều.
- Xử lý chính xác các ô gộp dọc (w:vMerge) ở cột Ghi chú (VD: 1 ô ghi chú
  "Dạy thay đồng chí Trần Quang Phong (12/12/2026 – Sáng thứ 7)" áp dụng cho nhiều dòng).
- Tự gợi ý khớp tên giáo viên từ Word (VD "Hoàng Thị Thanh Hường") sang tên chuẩn
  trong danh mục TKB (VD "Hoàng T.Thanh Hường") NHƯNG chỉ gợi ý khi duy nhất 1 người khớp;
  tuyệt đối không tự gộp mờ khi có từ 2 người gần giống (trùng tên).
"""

from __future__ import annotations

import io
import pathlib
import re
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from typing import Sequence

from tkb_parser import normalize_teacher_name

_W_NS = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


class DocxSubParseError(ValueError):
    """Lỗi khi đọc file phân công dạy thay .docx."""


@dataclass
class ParsedSubRow:
    """Một dòng phân công dạy thay bóc tách từ file .docx (chờ người dùng xác nhận)."""

    session: str  # "Sáng" | "Chiều" | ""
    day: int | None  # 2..7
    period: int | None  # 1..5
    periods_count: int
    class_name: str
    subject_name: str
    sub_teacher_raw: str
    absent_teacher_raw: str
    note_raw: str
    sub_match: str | None = None
    sub_match_status: str = "unmatched"  # exact | normalized | ambiguous | unmatched
    absent_match: str | None = None
    absent_match_status: str = "unmatched"


def _cell_text(tc: ET.Element) -> str:
    parts: list[str] = []
    for p in tc.findall(f".//{_W_NS}p"):
        t = "".join((node.text or "") for node in p.findall(f".//{_W_NS}t")).strip()
        if t:
            parts.append(t)
    return " ".join(parts).strip()


def _cell_vmerge(tc: ET.Element) -> str | None:
    """Trả về 'restart', 'continue', hoặc None cho thuộc tính w:vMerge của ô bảng Word."""
    tc_pr = tc.find(f"{_W_NS}tcPr")
    if tc_pr is None:
        return None
    vm = tc_pr.find(f"{_W_NS}vMerge")
    if vm is None:
        return None
    val = vm.attrib.get(f"{_W_NS}val", "continue")
    return "restart" if val == "restart" else "continue"


def _extract_periods(period_text: str) -> list[int]:
    """Bóc tách danh sách số tiết (1..5) từ chuỗi như 'Tiết 1', 'Tiết 3, 4', 'T2-3'."""
    nums = [int(m) for m in re.findall(r"\b([1-5])\b", period_text or "")]
    seen: set[int] = set()
    ordered: list[int] = []
    for n in nums:
        if n not in seen:
            seen.add(n)
            ordered.append(n)
    return ordered


def _extract_day_and_session(text: str, default_session: str) -> tuple[int | None, str]:
    low = (text or "").casefold()
    day: int | None = None
    m_day = re.search(r"th[ứu]\s*([2-7])", low)
    if m_day:
        day = int(m_day.group(1))
    session = default_session
    if "sáng" in low or "sang" in low:
        session = "Sáng"
    elif "chiều" in low or "chieu" in low:
        session = "Chiều"
    return day, session


def _extract_absent_teacher(note: str) -> str:
    """Trích xuất tên giáo viên được dạy thay từ cột Ghi chú.

    Ví dụ thực tế trong file của trường:
    - "Dạy thay đồng chí Nguyễn Thị Phương đi hỗ trợ GVDG (Sáng thứ 4 – 11/11)" -> "Nguyễn Thị Phương"
    - "Dạy thay đồng chí Trần Quang Phong (12/12/2026 – Sáng thứ 7)" -> "Trần Quang Phong"
    - "Dạy thay đ/c Lưu Quốc Huy (Sáng thứ 7)" -> "Lưu Quốc Huy"
    """
    if not note:
        return ""
    clean = normalize_teacher_name(note)
    m = re.search(
        r"dạy\s+thay\s+(?:đồng\s+chí|đ/c|đc|thầy|cô|gv)?\s*([^(\n;]+)",
        clean,
        flags=re.IGNORECASE,
    )
    if not m:
        return ""
    candidate = m.group(1).strip(" :-–—.,")
    # Cắt bỏ phần lý do phía sau tên (đi công tác, đi hỗ trợ, nghỉ phép, ốm, bận, họp...)
    candidate = re.split(
        r"\s+(?:đi\b|nghỉ\b|bận\b|ốm\b|họp\b|công\s+tác\b|hỗ\s+trợ\b|tập\s+huấn\b|chấm\b|coi\b|từ\b|ngày\b|sáng\b|chiều\b|thứ\b)",
        candidate,
        maxsplit=1,
        flags=re.IGNORECASE,
    )[0].strip(" :-–—.,")
    return normalize_teacher_name(candidate)


def _name_thi_signature(name: str) -> str:
    """Đưa các biến thể viết tắt 'Thị' / 'T.' / 'T. ' về cùng chữ ký để gợi ý khớp an toàn."""
    s = normalize_teacher_name(name).casefold()
    # Chuẩn hóa ' thị ' hoặc ' t. ' hoặc ' t.' thành ' t. '
    s = re.sub(r"\bthị\b", "t.", s)
    s = re.sub(r"\bt\.\s*", "t. ", s)
    return " ".join(s.split())


def suggest_catalog_match(
    raw_name: str,
    catalog_names: Sequence[str],
) -> tuple[str | None, str]:
    """Gợi ý khớp tên giáo viên đọc từ Word vào danh mục chuẩn TKB.

    Quy tắc an toàn:
    1. Khớp chính xác sau chuẩn hóa NFC + khoảng trắng -> ('Tên', 'exact')
    2. Khớp duy nhất 1 người sau quy đổi 'Thị' <-> 'T.' -> ('Tên', 'normalized')
    3. Có >= 2 người khớp (VD trùng tên phân biệt bằng viết tắt) -> (None, 'ambiguous')
    4. Không khớp ai -> (None, 'unmatched')
    """
    norm = normalize_teacher_name(raw_name)
    if not norm:
        return None, "unmatched"

    norm_low = norm.casefold()
    for c in catalog_names:
        if normalize_teacher_name(c).casefold() == norm_low:
            return c, "exact"

    sig = _name_thi_signature(norm)
    sig_hits = [c for c in catalog_names if _name_thi_signature(c) == sig]
    if len(sig_hits) == 1:
        return sig_hits[0], "normalized"
    if len(sig_hits) > 1:
        return None, "ambiguous"

    return None, "unmatched"


def parse_substitution_docx_bytes(
    data: bytes,
    catalog_names: Sequence[str] = (),
    filename: str = "phan_cong_day_thay.docx",
) -> list[ParsedSubRow]:
    """Đọc các bảng phân công dạy thay trong file .docx (hỗ trợ ô gộp dọc w:vMerge)."""
    if not data:
        raise DocxSubParseError(f"File '{filename}' rỗng.")
    try:
        zf = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile as exc:
        raise DocxSubParseError(
            f"File '{filename}' không phải định dạng Word (.docx) hợp lệ."
        ) from exc

    with zf:
        if "word/document.xml" not in zf.namelist():
            raise DocxSubParseError(f"File '{filename}' thiếu nội dung word/document.xml.")
        root = ET.fromstring(zf.read("word/document.xml"))

    body = root.find(f"{_W_NS}body")
    if body is None:
        return []

    # Xác định ngữ cảnh Buổi Sáng / Buổi Chiều đứng trước từng bảng
    current_session = ""
    results: list[ParsedSubRow] = []

    for child in list(body):
        tag = child.tag
        if tag == f"{_W_NS}p":
            txt = "".join((t.text or "") for t in child.findall(f".//{_W_NS}t")).strip()
            low = txt.casefold()
            if "buổi sáng" in low or "buoi sang" in low:
                current_session = "Sáng"
            elif "buổi chiều" in low or "buoi chieu" in low:
                current_session = "Chiều"
            continue

        if tag != f"{_W_NS}tbl":
            continue

        rows_el = child.findall(f"./{_W_NS}tr")
        if len(rows_el) < 2:
            continue

        # Xác định cột từ hàng tiêu đề
        header_cells = [_cell_text(tc).casefold() for tc in rows_el[0].findall(f"./{_W_NS}tc")]
        if not any("dạy thay" in h or "giáo viên" in h for h in header_cells):
            continue

        col_sub = next((i for i, h in enumerate(header_cells) if "giáo viên" in h or "dạy thay" in h), 1)
        col_subj = next((i for i, h in enumerate(header_cells) if "môn" in h), 2)
        col_cls = next((i for i, h in enumerate(header_cells) if "lớp" in h), 3)
        col_time = next((i for i, h in enumerate(header_cells) if "thời gian" in h or "tiết" in h), 4)
        col_note = next((i for i, h in enumerate(header_cells) if "ghi chú" in h), 5)

        # Theo dõi giá trị ô gộp dọc (vMerge) cho từng cột
        last_vmerge_vals: dict[int, str] = {}
        last_nonempty_note = ""

        for tr in rows_el[1:]:
            tcs = tr.findall(f"./{_W_NS}tc")
            row_texts: list[str] = []
            for idx, tc in enumerate(tcs):
                txt = _cell_text(tc)
                vm = _cell_vmerge(tc)
                if vm == "restart":
                    last_vmerge_vals[idx] = txt
                    row_texts.append(txt)
                elif vm == "continue":
                    row_texts.append(last_vmerge_vals.get(idx, ""))
                else:
                    last_vmerge_vals.pop(idx, None)
                    row_texts.append(txt)

            def _get(c_idx: int) -> str:
                return row_texts[c_idx].strip() if c_idx < len(row_texts) else ""

            sub_raw = normalize_teacher_name(_get(col_sub))
            subj_raw = normalize_teacher_name(_get(col_subj))
            cls_raw = normalize_teacher_name(_get(col_cls))
            time_raw = _get(col_time)
            note_raw = _get(col_note)

            # Bỏ qua dòng trống (VD bảng mẫu chưa điền trong TKB tuần 18)
            if not sub_raw:
                continue

            if note_raw:
                last_nonempty_note = note_raw
            else:
                # Fallback khi file Word không gộp ô mà chỉ để trống dòng dưới cùng nhóm
                note_raw = last_nonempty_note

            absent_raw = _extract_absent_teacher(note_raw)
            day_val, sess_val = _extract_day_and_session(f"{time_raw} {note_raw}", current_session)
            periods = _extract_periods(time_raw)

            sub_match, sub_status = suggest_catalog_match(sub_raw, catalog_names)
            abs_match, abs_status = suggest_catalog_match(absent_raw, catalog_names)

            if periods:
                for p in periods:
                    results.append(
                        ParsedSubRow(
                            session=sess_val,
                            day=day_val,
                            period=p,
                            periods_count=1,
                            class_name=cls_raw,
                            subject_name=subj_raw,
                            sub_teacher_raw=sub_raw,
                            absent_teacher_raw=absent_raw,
                            note_raw=note_raw,
                            sub_match=sub_match,
                            sub_match_status=sub_status,
                            absent_match=abs_match,
                            absent_match_status=abs_status,
                        )
                    )
            else:
                results.append(
                    ParsedSubRow(
                        session=sess_val,
                        day=day_val,
                        period=None,
                        periods_count=1,
                        class_name=cls_raw,
                        subject_name=subj_raw,
                        sub_teacher_raw=sub_raw,
                        absent_teacher_raw=absent_raw,
                        note_raw=note_raw,
                        sub_match=sub_match,
                        sub_match_status=sub_status,
                        absent_match=abs_match,
                        absent_match_status=abs_status,
                    )
                )

    return results


def parse_substitution_docx_file(
    path: str | pathlib.Path,
    catalog_names: Sequence[str] = (),
) -> list[ParsedSubRow]:
    p = pathlib.Path(path)
    if not p.exists():
        raise DocxSubParseError(f"Không tìm thấy file: {p}")
    return parse_substitution_docx_bytes(p.read_bytes(), catalog_names=catalog_names, filename=p.name)
