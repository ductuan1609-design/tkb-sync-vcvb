"""Bộ giải mã nhị phân trực tiếp file .TKB (phần mềm xếp TKB, bảng mã UTF-16LE).

Cấu trúc đã kiểm chứng trên toàn bộ file .TKB thực tế của trường PT Vùng cao Việt Bắc:
- Header 1 & Header 2: chuỗi UTF-16LE kèm độ dài 4-byte uint32 little-endian.
- Danh mục Lớp (nc), Môn học (ns), Giáo viên (nt), Khối (ng), Tổ chuyên môn (nd).
- Lưới TKB theo Lớp (Class TT): nc x 30 ô (Thứ 2..Thứ 7 x 5 tiết), mỗi ô 3 int32:
  (subject_id_1based, teacher_id_1based, flag). Giá trị 0 = trống, 255 = khóa/nghỉ.
- Lưới TKB theo Giáo viên (Teacher TT): nt x 30 ô, dùng để kiểm chứng chéo.
"""

from __future__ import annotations

import datetime as dt
import pathlib
import re
import struct
import unicodedata
from dataclasses import dataclass, field
from typing import Iterable, Sequence

DEFAULT_SH_KEYWORDS = ("Sinh hoạt", "SH")
TKB_MAGIC_VERSION = 84  # 0x54
SLOTS_PER_WEEK = 30  # 6 ngày (T2..T7) x 5 tiết/buổi
SLOT_BYTE_SIZE = 12  # 3 x int32
ENTITY_GRID_BYTES = SLOTS_PER_WEEK * SLOT_BYTE_SIZE  # 360 bytes


class TKBParseError(ValueError):
    """Lỗi khi đọc hoặc giải mã file .TKB không hợp lệ."""


@dataclass(frozen=True)
class ScheduleSlot:
    """Một ô tiết dạy đơn lẻ đọc từ lưới TKB."""

    class_name: str
    day: int  # 2..7 (Thứ 2 .. Thứ 7)
    period: int  # 1..5 (Tiết 1 .. Tiết 5)
    subject_id: int
    subject_name: str
    subject_code: str
    teacher_id: int
    teacher_raw_name: str
    teacher_name: str
    teacher_code: str

    def to_dict(self) -> dict:
        return {
            "class_name": self.class_name,
            "day": self.day,
            "period": self.period,
            "subject_id": self.subject_id,
            "subject_name": self.subject_name,
            "subject_code": self.subject_code,
            "teacher_id": self.teacher_id,
            "teacher_raw_name": self.teacher_raw_name,
            "teacher_name": self.teacher_name,
            "teacher_code": self.teacher_code,
        }

    @classmethod
    def from_dict(cls, item: dict) -> "ScheduleSlot":
        return cls(
            class_name=item["class_name"],
            day=int(item["day"]),
            period=int(item["period"]),
            subject_id=int(item["subject_id"]),
            subject_name=item["subject_name"],
            subject_code=item["subject_code"],
            teacher_id=int(item["teacher_id"]),
            teacher_raw_name=item.get("teacher_raw_name", item["teacher_name"]),
            teacher_name=normalize_teacher_name(item["teacher_name"]),
            teacher_code=item.get("teacher_code", ""),
        )


@dataclass
class ParsedTKB:
    """Kết quả giải mã hoàn chỉnh của một file .TKB."""

    filename: str
    school_name: str
    school_code: str
    school_year: str
    file_date: str
    classes: list[str]
    subjects: list[tuple[str, str]]  # (tên môn, ký hiệu)
    teachers: list[tuple[str, str]]  # (họ tên chuẩn hóa, mã GV)
    slots: list[ScheduleSlot]
    warnings: list[str] = field(default_factory=list)
    departments: list[str] = field(default_factory=list)
    teacher_catalog: list[dict] = field(default_factory=list)

    @property
    def is_empty(self) -> bool:
        return len(self.slots) == 0


class _BinaryReader:
    def __init__(self, data: bytes, pos: int = 0) -> None:
        self.data = data
        self.pos = pos
        self.length = len(data)

    def _ensure(self, n: int) -> None:
        if self.pos < 0 or self.pos + n > self.length:
            raise TKBParseError(
                f"File .TKB bị cắt cụt hoặc hỏng cấu trúc tại vị trí byte 0x{self.pos:x}."
            )

    def u32(self) -> int:
        self._ensure(4)
        val = struct.unpack_from("<I", self.data, self.pos)[0]
        self.pos += 4
        return val

    def i32(self) -> int:
        self._ensure(4)
        val = struct.unpack_from("<i", self.data, self.pos)[0]
        self.pos += 4
        return val

    def raw(self, n: int) -> bytes:
        self._ensure(n)
        chunk = self.data[self.pos : self.pos + n]
        self.pos += n
        return chunk

    def wstr(self, max_len: int = 2000) -> str:
        n = self.u32()
        if n > max_len:
            raise TKBParseError(
                f"Độ dài chuỗi bất thường ({n} ký tự) tại byte 0x{self.pos - 4:x}. "
                "File có thể không phải định dạng .TKB chuẩn."
            )
        byte_len = n * 2
        self._ensure(byte_len)
        raw_bytes = self.data[self.pos : self.pos + byte_len]
        self.pos += byte_len
        try:
            return raw_bytes.decode("utf-16le")
        except UnicodeDecodeError as exc:
            raise TKBParseError(
                f"Không thể giải mã chuỗi UTF-16LE tại byte 0x{self.pos - byte_len:x}."
            ) from exc


def normalize_teacher_name(name: str) -> str:
    """Chuẩn hóa tên giáo viên: CHỈ chuẩn hóa Unicode NFC và gom khoảng trắng thừa.

    TUYỆT ĐỐI không gộp mờ (fuzzy merge) các tên gần giống nhau.
    Ví dụ: 'Nguyễn T. Vân Anh' và 'Nguyễn Thị Vân Anh' luôn là 2 giáo viên khác nhau.
    """
    nfc = unicodedata.normalize("NFC", name or "")
    return " ".join(nfc.split())


def normalize_text_key(text: str) -> str:
    """Chuẩn hóa chuỗi để so khớp không phân biệt hoa/thường cho từ khóa môn học."""
    return normalize_teacher_name(text).casefold()


def parse_sh_keywords(raw_keywords: str | Sequence[str] | None) -> tuple[str, ...]:
    """Tách danh sách từ khóa tiết Sinh hoạt từ chuỗi cấu hình (phân tách bởi dấu phẩy/; /xuống dòng)."""
    if raw_keywords is None:
        return DEFAULT_SH_KEYWORDS
    if isinstance(raw_keywords, str):
        parts = re.split(r"[,;\n]+", raw_keywords)
    else:
        parts = list(raw_keywords)
    cleaned: list[str] = []
    seen: set[str] = set()
    for part in parts:
        item = normalize_teacher_name(str(part))
        key = item.casefold()
        if item and key not in seen:
            seen.add(key)
            cleaned.append(item)
    return tuple(cleaned) if cleaned else DEFAULT_SH_KEYWORDS


def is_sinh_hoat_subject(
    subject_name: str,
    subject_code: str,
    sh_keywords: Sequence[str] = DEFAULT_SH_KEYWORDS,
) -> bool:
    """Kiểm tra một tiết học có phải tiết Sinh hoạt cần trừ hay không.

    So khớp chính xác (không phân biệt chữ hoa/thường sau chuẩn hóa NFC & khoảng trắng)
    với tên môn học hoặc mã ký hiệu môn học.
    """
    name_key = normalize_text_key(subject_name)
    code_key = normalize_text_key(subject_code)
    kw_keys = {normalize_text_key(k) for k in sh_keywords if k and k.strip()}
    return (name_key in kw_keys) or (code_key in kw_keys)


def _locate_teacher_extra_end(
    data: bytes,
    p_after_depts: int,
    nc: int,
    nt: int,
    raw_teachers: list[tuple[str, str]],
) -> int:
    """Định vị chính xác điểm kết thúc khối hồ sơ mở rộng giáo viên."""

    def _walk_from(start_pos: int) -> int | None:
        try:
            r = _BinaryReader(data, start_pos)
            for idx in range(nt):
                r.raw(39)
                _email = r.wstr(max_len=300)
                fname = r.wstr(max_len=300)
                if idx == 0 and raw_teachers and fname != raw_teachers[0][0]:
                    return None
                r.raw(7)
                _phone = r.wstr(max_len=100)
            return r.pos
        except TKBParseError:
            return None

    # 1. Công thức chuẩn đã kiểm chứng trên toàn bộ 77 file .TKB
    expected_start = p_after_depts + nc * 1070 + 36402
    end_pos = _walk_from(expected_start)
    if end_pos is not None:
        return end_pos

    # 2. Fallback an toàn nếu số lượng khối/tổ/môn ở năm học mới thay đổi
    if raw_teachers:
        t0_name = raw_teachers[0][0]
        encoded_t0 = struct.pack("<I", len(t0_name)) + t0_name.encode("utf-16le")
        search_pos = p_after_depts
        while True:
            hit = data.find(encoded_t0, search_pos)
            if hit == -1:
                break
            # Quét ngược tìm độ dài chuỗi email đứng ngay trước fname (tối đa 300 ký tự)
            for email_chars in range(0, 200):
                email_start = hit - 4 - email_chars * 2
                if email_start < p_after_depts + 39:
                    break
                cand_len = struct.unpack_from("<I", data, email_start)[0]
                if cand_len == email_chars:
                    cand_rec_start = email_start - 39
                    end_pos = _walk_from(cand_rec_start)
                    if end_pos is not None:
                        return end_pos
            search_pos = hit + 2

    raise TKBParseError(
        "Không tìm thấy khối dữ liệu giáo viên mở rộng trong file .TKB. "
        "Phiên bản phần mềm TKB có thể khác cấu trúc đã kiểm chứng."
    )


def parse_tkb_bytes(data: bytes, filename: str = "uploaded.TKB") -> ParsedTKB:
    """Giải mã trực tiếp nội dung nhị phân của một file .TKB."""
    if not data or len(data) < 512:
        raise TKBParseError(
            f"File '{filename}' rỗng hoặc quá nhỏ ({len(data)} byte), không phải file .TKB hợp lệ."
        )

    r = _BinaryReader(data, 0)
    version = r.u32()
    declared_len = r.u32()
    if version != TKB_MAGIC_VERSION:
        raise TKBParseError(
            f"File '{filename}' không đúng định dạng .TKB hỗ trợ "
            f"(mã header={version}, kỳ vọng={TKB_MAGIC_VERSION})."
        )
    if declared_len != len(data):
        raise TKBParseError(
            f"File '{filename}' có kích thước thực ({len(data):,} byte) không khớp "
            f"kích thước khai báo trong header ({declared_len:,} byte). File có thể bị hỏng."
        )

    # Đọc Header 1 (từ offset 10)
    r.pos = 10
    _h_sig1 = r.wstr()
    _h_sig2 = r.wstr()
    _h_code = r.wstr()
    h_school = r.wstr()
    r.raw(8)
    _h_year = r.wstr()
    r.raw(29)
    h_date = r.wstr()
    r.raw(216)

    # Đọc Header 2 và kiểm tra khớp tên trường
    school_name = r.wstr()
    if school_name != h_school:
        raise TKBParseError(
            f"Cấu trúc Header 2 của file '{filename}' không khớp tên trường "
            f"('{school_name}' != '{h_school}')."
        )
    _unk = r.u32()
    school_code = r.wstr()
    school_year = r.wstr()
    r.raw(8)

    # Danh mục Lớp
    nc = r.u32()
    if not (1 <= nc <= 500):
        raise TKBParseError(f"Số lượng lớp không hợp lệ trong file '{filename}': {nc}.")
    classes: list[str] = []
    for _ in range(nc):
        classes.append(normalize_teacher_name(r.wstr()))
        r.raw(6)

    _sep = r.u32()

    # Danh mục Môn học
    ns = r.u32()
    if not (1 <= ns <= 300):
        raise TKBParseError(f"Số lượng môn học không hợp lệ trong file '{filename}': {ns}.")
    subjects: list[tuple[str, str]] = []
    for _ in range(ns):
        sname = normalize_teacher_name(r.wstr())
        scode = normalize_teacher_name(r.wstr())
        r.raw(6)
        subjects.append((sname, scode))

    # Danh mục Giáo viên
    nt = r.u32()
    if not (1 <= nt <= 2000):
        raise TKBParseError(f"Số lượng giáo viên không hợp lệ trong file '{filename}': {nt}.")
    raw_teachers: list[tuple[str, str]] = []
    norm_teachers: list[tuple[str, str]] = []
    for _ in range(nt):
        t_raw = r.wstr()
        t_code = normalize_teacher_name(r.wstr())
        r.raw(6)
        raw_teachers.append((t_raw, t_code))
        norm_teachers.append((normalize_teacher_name(t_raw), t_code))

    # Danh mục Khối & Tổ chuyên môn
    ng = r.u32()
    if ng > 200:
        raise TKBParseError(f"Số lượng khối không hợp lệ trong file '{filename}': {ng}.")
    for _ in range(ng):
        r.wstr()

    nd = r.u32()
    if nd > 200:
        raise TKBParseError(f"Số lượng tổ chuyên môn không hợp lệ trong file '{filename}': {nd}.")
    departments: list[str] = []
    for _ in range(nd):
        departments.append(normalize_teacher_name(r.wstr()))
    p_after_depts = r.pos

    # Trích xuất Tổ chuyên môn cho từng giáo viên theo đúng thứ tự danh mục trong file .TKB
    # Ma trận Teacher x Dept (nt x nd) nằm ngay sau Class x Grade (nc x ng) + 12 byte
    non_teaching_depts = {
        "TT_TP",
        "GVCN",
        "QLHS",
        "ĐÀO TẠO",
        "P.TTKT-ĐBCL",
        "P.QL HSSV-AN",
        "P.TCHC",
    }
    td_base = p_after_depts + nc * ns * 30 + 33720 + nc * ng + 12
    teacher_depts_map: list[str] = []
    if nd > 0 and td_base + nt * nd <= len(data):
        for ti in range(nt):
            row_off = td_base + ti * nd
            matched_depts = [
                departments[j] for j in range(nd) if data[row_off + j] != 0
            ]
            teaching = [d for d in matched_depts if d.upper() not in non_teaching_depts]
            chosen = teaching[0] if teaching else (matched_depts[0] if matched_depts else "")
            teacher_depts_map.append(chosen)
    else:
        teacher_depts_map = [""] * nt

    # Dựng danh mục giáo viên đầy đủ theo đúng thứ tự TKB (loại trùng tên chính xác sau chuẩn hóa)
    teacher_catalog: list[dict] = []
    seen_catalog_names: set[str] = set()
    for idx, (t_norm, t_code) in enumerate(norm_teachers):
        if not t_norm or t_norm in seen_catalog_names:
            continue
        seen_catalog_names.add(t_norm)
        teacher_catalog.append(
            {
                "order_index": len(teacher_catalog) + 1,
                "teacher_name": t_norm,
                "teacher_code": t_code,
                "department": teacher_depts_map[idx] if idx < len(teacher_depts_map) else "",
            }
        )

    # Nhảy qua khối trung gian tới cuối hồ sơ mở rộng GV
    p_after_tch_ext = _locate_teacher_extra_end(data, p_after_depts, nc, nt, raw_teachers)

    # Khối ma trận màu môn + lớp-môn + tổ-môn -> danh mục ban/nhóm lớp (tracks)
    p_tracks = p_after_tch_ext + (ns * 24 + nc * ns * 4 + nd * ns + 4)
    r.pos = p_tracks
    n_tracks = r.u32()
    if n_tracks > 200:
        raise TKBParseError(
            f"Số lượng ban/nhóm lớp không hợp lệ ({n_tracks}) tại 0x{p_tracks:x}."
        )
    for _ in range(n_tracks):
        r.wstr()
    for _ in range(n_tracks):
        r.u32()
    p_after_tracks = r.pos

    # Lưới Class TT (nc x 360) và Teacher TT (nt x 360)
    cls_tt_off = p_after_tracks + 25312
    tch_tt_off = cls_tt_off + nc * ENTITY_GRID_BYTES
    tch_tt_end = tch_tt_off + nt * ENTITY_GRID_BYTES
    if tch_tt_end > len(data):
        raise TKBParseError(
            f"File '{filename}' bị thiếu dữ liệu lưới TKB (cần {tch_tt_end:,} byte)."
        )

    slots: list[ScheduleSlot] = []
    cls_set: set[tuple[int, int, int, int]] = set()
    warnings: list[str] = []

    for c_idx in range(nc):
        base = cls_tt_off + c_idx * ENTITY_GRID_BYTES
        for slot_idx in range(SLOTS_PER_WEEK):
            s_id, t_id, _flg = struct.unpack_from("<3i", data, base + slot_idx * SLOT_BYTE_SIZE)
            if s_id in (0, 255) and t_id == 0:
                continue
            if 1 <= s_id <= ns and 1 <= t_id <= nt:
                day = slot_idx // 5 + 2
                period = slot_idx % 5 + 1
                sname, scode = subjects[s_id - 1]
                t_raw, t_code = raw_teachers[t_id - 1]
                t_norm = norm_teachers[t_id - 1][0]
                slots.append(
                    ScheduleSlot(
                        class_name=classes[c_idx],
                        day=day,
                        period=period,
                        subject_id=s_id,
                        subject_name=sname,
                        subject_code=scode,
                        teacher_id=t_id,
                        teacher_raw_name=t_raw,
                        teacher_name=t_norm,
                        teacher_code=t_code,
                    )
                )
                cls_set.add((c_idx + 1, slot_idx, s_id, t_id))
            else:
                warnings.append(
                    f"Bỏ qua ô bất thường tại lớp {classes[c_idx]} "
                    f"(T{slot_idx // 5 + 2}-t{slot_idx % 5 + 1}): subject_id={s_id}, teacher_id={t_id}."
                )

    # Đối chiếu chéo với lưới Teacher TT để phát hiện trùng giờ (nếu có)
    tch_set: set[tuple[int, int, int, int]] = set()
    for t_idx in range(nt):
        base = tch_tt_off + t_idx * ENTITY_GRID_BYTES
        for slot_idx in range(SLOTS_PER_WEEK):
            c_id, s_id, _flg = struct.unpack_from("<3i", data, base + slot_idx * SLOT_BYTE_SIZE)
            if c_id in (0, 255) and s_id == 0:
                continue
            if 1 <= c_id <= nc and 1 <= s_id <= ns:
                tch_set.add((c_id, slot_idx, s_id, t_idx + 1))

    diff_only_in_cls = cls_set - tch_set
    if diff_only_in_cls:
        warnings.append(
            f"Phát hiện {len(diff_only_in_cls)} tiết có giáo viên bị xếp trùng giờ ở 2 lớp cùng lúc "
            "(hệ thống vẫn đếm đầy đủ theo lưới TKB lớp)."
        )

    if not slots:
        warnings.append(
            f"File '{filename}' hợp lệ nhưng chưa có ô tiết nào được xếp (0 tiết). "
            "Vui lòng kiểm tra xem có chọn nhầm file mẫu tổng chưa xếp lịch không."
        )

    return ParsedTKB(
        filename=filename,
        school_name=school_name,
        school_code=school_code,
        school_year=school_year,
        file_date=h_date,
        classes=classes,
        subjects=subjects,
        teachers=norm_teachers,
        slots=slots,
        warnings=warnings,
        departments=departments,
        teacher_catalog=teacher_catalog,
    )


def parse_tkb_file(path: str | pathlib.Path) -> ParsedTKB:
    """Đọc và giải mã file .TKB từ đường dẫn trên đĩa."""
    p = pathlib.Path(path)
    if not p.exists():
        raise TKBParseError(f"Không tìm thấy file: {p}")
    try:
        data = p.read_bytes()
    except OSError as exc:
        raise TKBParseError(f"Không thể đọc file '{p.name}': {exc}") from exc
    return parse_tkb_bytes(data, filename=p.name)


def default_month_for_monday(monday: dt.date) -> tuple[int, int, str]:
    """Quy ước gán tháng mặc định theo tháng chứa ngày thứ Hai đầu tuần.

    Ví dụ:
    - 31/08/2026 -> (2026, 8, 'Tháng 8 năm 2026')
    - 07/09/2026 -> (2026, 9, 'Tháng 9 năm 2026')
    - 04/01/2027 -> (2027, 1, 'Tháng 1 năm 2027')
    """
    return monday.year, monday.month, f"Tháng {monday.month} năm {monday.year}"


def suggest_metadata_from_filename(filename: str) -> dict:
    """Tự động gợi ý Số tuần, Ngày thứ Hai đầu tuần và Nhãn mảnh nguồn từ tên file .TKB."""
    stem = pathlib.Path(filename).stem
    upper = stem.upper()

    # 1. Gợi ý số tuần: TKB01, TKB 15, TUAN 03, TUẦN 4
    week_num: int | None = None
    m_week = re.search(r"(?:TKB|TUAN|TUẦN)\s*0*(\d{1,2})\b", upper)
    if m_week:
        week_num = int(m_week.group(1))

    # 2. Gợi ý ngày bắt đầu (dd.mm.yy, dd.mm.yyyy, dd/mm/yyyy, dd-mm-yy)
    monday_date: dt.date | None = None
    for m_date in re.finditer(r"(\d{1,2})[./-](\d{1,2})[./-](\d{2,4})", stem):
        d_val, m_val, y_val = int(m_date.group(1)), int(m_date.group(2)), int(m_date.group(3))
        if y_val < 100:
            y_val += 2000
        try:
            monday_date = dt.date(y_val, m_val, d_val)
            break
        except ValueError:
            continue

    # 3. Gợi ý nhãn mảnh nguồn: VD K12-Sáng, K11-Sáng, K10-Chiều, Toàn trường
    grade_match = re.search(r"\b(K10|K11|K12)\b", upper)
    if not grade_match:
        grade_match_full = re.search(r"KH[OỐ]I\s*(10|11|12)", upper)
        grade_str = f"K{grade_match_full.group(1)}" if grade_match_full else ""
    else:
        grade_str = grade_match.group(1)

    has_sang = bool(re.search(r"\bSANG\b|SÁNG", upper))
    has_chieu = bool(re.search(r"\bCHIEU\b|CHIỀU", upper))
    session_str = ""
    if has_sang and not has_chieu:
        session_str = "Sáng"
    elif has_chieu and not has_sang:
        session_str = "Chiều"

    if grade_str and session_str:
        slot_label = f"{grade_str}-{session_str}"
    elif grade_str:
        slot_label = grade_str
    elif session_str:
        slot_label = session_str
    else:
        slot_label = "Toàn trường"

    return {
        "week_number": week_num,
        "monday_date": monday_date,
        "slot_label": slot_label,
    }


def _levenshtein(a: str, b: str) -> int:
    if a == b:
        return 0
    if not a:
        return len(b)
    if not b:
        return len(a)
    if len(a) < len(b):
        a, b = b, a
    prev = list(range(len(b) + 1))
    for i, ca in enumerate(a, 1):
        curr = [i]
        for j, cb in enumerate(b, 1):
            cost = 0 if ca == cb else 1
            curr.append(min(curr[j - 1] + 1, prev[j] + 1, prev[j - 1] + cost))
        prev = curr
    return prev[-1]


def find_similar_teacher_names(
    names: Iterable[str],
    max_distance: int = 2,
) -> list[tuple[str, str, int]]:
    """Phát hiện các cặp tên giáo viên khác nhau nhưng chỉ lệch 1–2 ký tự (CHỈ CẢNH BÁO, KHÔNG TỰ GỘP)."""
    unique = sorted({normalize_teacher_name(n) for n in names if n and n.strip()})
    pairs: list[tuple[str, str, int]] = []
    n = len(unique)
    for i in range(n):
        a = unique[i]
        a_low = a.casefold()
        for j in range(i + 1, n):
            b = unique[j]
            if abs(len(a) - len(b)) > max_distance:
                continue
            dist = _levenshtein(a_low, b.casefold())
            if 1 <= dist <= max_distance:
                pairs.append((a, b, dist))
    return pairs
