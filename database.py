"""Quản lý cơ sở dữ liệu SQLite cục bộ theo cơ chế Mảnh nguồn (Source Slot).

Mỗi (Tuần, Nhãn mảnh nguồn) lưu độc lập:
- Tên file .TKB gốc nguyên bản (original_filename)
- Toàn bộ danh sách ô tiết đã giải mã (parsed_json)
- Nguồn kế thừa (nếu kế thừa từ tuần trước)

Khi nạp lại cùng Nhãn mảnh nguồn trong cùng Tuần -> thay thế sạch mảnh đó, giữ nguyên các mảnh khác,
tự tính lại tổng tuần mà tuyệt đối không bị cộng đúp.
"""

from __future__ import annotations

import base64
import datetime as dt
import json
import pathlib
import sqlite3
import zlib
from collections import defaultdict
from dataclasses import dataclass
from typing import Sequence

from tkb_parser import (
    DEFAULT_SH_KEYWORDS,
    ParsedTKB,
    ScheduleSlot,
    default_month_for_monday,
    find_similar_teacher_names,
    is_sinh_hoat_subject,
    normalize_teacher_name,
    parse_sh_keywords,
)


@dataclass
class WeekRecord:
    week_number: int
    monday_date: str  # YYYY-MM-DD
    month_label: str  # VD: Tháng 8 năm 2026
    month_year: int
    month_num: int
    updated_at: str

    @property
    def monday_dt(self) -> dt.date:
        return dt.date.fromisoformat(self.monday_date)

    @property
    def monday_display(self) -> str:
        return self.monday_dt.strftime("%d/%m/%Y")

    @property
    def week_header(self) -> str:
        return f"Tuần {self.week_number} (từ {self.monday_display})"


@dataclass
class SourceSlotRecord:
    week_number: int
    slot_label: str
    original_filename: str
    total_slots: int
    uploaded_at: str
    inherited_from_week: int | None
    slots: list[ScheduleSlot]


ADJ_TYPE_LABELS = {
    "substitute": "Dạy thay",
    "deduct_only": "Chỉ trừ giờ (nghỉ)",
    "add_only": "Chỉ cộng giờ (dạy bù / tăng tiết)",
}


@dataclass
class AdjustmentRecord:
    """Một phiếu điều chỉnh / dạy thay trong tuần."""

    id: int
    week_number: int
    adj_type: str  # 'substitute' | 'deduct_only' | 'add_only'
    day: int | None  # 2..7
    period: int | None  # 1..5
    session: str  # 'Sáng' | 'Chiều' | ''
    class_name: str
    subject_name: str
    absent_teacher: str
    sub_teacher: str
    periods_count: int
    reason: str
    source_note: str
    created_at: str

    @property
    def type_label(self) -> str:
        return ADJ_TYPE_LABELS.get(self.adj_type, self.adj_type)

    @property
    def time_display(self) -> str:
        parts: list[str] = []
        if self.session:
            parts.append(self.session)
        if self.day:
            if self.period:
                parts.append(f"T{self.day}-t{self.period}")
            else:
                parts.append(f"T{self.day}")
        elif self.period:
            parts.append(f"Tiết {self.period}")
        return " ".join(parts)

    @property
    def context_tag(self) -> str:
        bits = [b for b in (self.time_display, self.class_name, self.subject_name) if b]
        return ", ".join(bits)


def _format_schedule_detail(slots: Sequence[ScheduleSlot], sh_keywords: Sequence[str]) -> str:
    """Định dạng danh sách lớp - thứ/tiết gọn, dễ đối chiếu."""
    by_cls: dict[str, list[str]] = defaultdict(list)
    ordered = sorted(slots, key=lambda s: (s.class_name, s.day, s.period, s.subject_name))
    for s in ordered:
        tag = f"T{s.day}-t{s.period}"
        if is_sinh_hoat_subject(s.subject_name, s.subject_code, sh_keywords):
            tag += "(SH)"
        by_cls[s.class_name].append(tag)
    return "; ".join(f"{cls}: {', '.join(items)}" for cls, items in by_cls.items())


class TKBDatabase:
    """Lớp truy xuất SQLite cục bộ cho ứng dụng đồng bộ TKB."""

    def __init__(self, db_path: str | pathlib.Path) -> None:
        self.db_path = pathlib.Path(db_path)
        self.db_path.parent.mkdir(parents=True, exist_ok=True)
        self._init_schema()

    def _connect(self) -> sqlite3.Connection:
        conn = sqlite3.connect(str(self.db_path))
        conn.row_factory = sqlite3.Row
        conn.execute("PRAGMA foreign_keys = ON;")
        return conn

    def _init_schema(self) -> None:
        with self._connect() as conn:
            conn.executescript(
                """
                CREATE TABLE IF NOT EXISTS settings (
                    key TEXT PRIMARY KEY,
                    value TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS weeks (
                    week_number INTEGER PRIMARY KEY,
                    monday_date TEXT NOT NULL,
                    month_label TEXT NOT NULL,
                    month_year INTEGER NOT NULL,
                    month_num INTEGER NOT NULL,
                    updated_at TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS source_slots (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    week_number INTEGER NOT NULL,
                    slot_label TEXT NOT NULL,
                    original_filename TEXT NOT NULL,
                    parsed_json TEXT NOT NULL,
                    total_slots INTEGER NOT NULL,
                    uploaded_at TEXT NOT NULL,
                    inherited_from_week INTEGER,
                    UNIQUE(week_number, slot_label),
                    FOREIGN KEY (week_number) REFERENCES weeks(week_number) ON DELETE CASCADE
                );

                CREATE TABLE IF NOT EXISTS teacher_catalog (
                    teacher_name TEXT PRIMARY KEY,
                    order_index INTEGER NOT NULL,
                    teacher_code TEXT NOT NULL DEFAULT '',
                    department TEXT NOT NULL DEFAULT '',
                    known_subjects TEXT NOT NULL DEFAULT ''
                );

                CREATE TABLE IF NOT EXISTS adjustments (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    week_number INTEGER NOT NULL,
                    adj_type TEXT NOT NULL,
                    day INTEGER,
                    period INTEGER,
                    session TEXT NOT NULL DEFAULT '',
                    class_name TEXT NOT NULL DEFAULT '',
                    subject_name TEXT NOT NULL DEFAULT '',
                    absent_teacher TEXT NOT NULL DEFAULT '',
                    sub_teacher TEXT NOT NULL DEFAULT '',
                    periods_count INTEGER NOT NULL DEFAULT 1,
                    reason TEXT NOT NULL DEFAULT '',
                    source_note TEXT NOT NULL DEFAULT '',
                    created_at TEXT NOT NULL,
                    FOREIGN KEY (week_number) REFERENCES weeks(week_number) ON DELETE CASCADE
                );
                """
            )

    # ---------------- Settings ----------------

    def get_setting(self, key: str, default: str = "") -> str:
        with self._connect() as conn:
            row = conn.execute("SELECT value FROM settings WHERE key = ?", (key,)).fetchone()
            return row["value"] if row else default

    def set_setting(self, key: str, value: str) -> None:
        with self._connect() as conn:
            conn.execute(
                "INSERT INTO settings(key, value) VALUES(?, ?) "
                "ON CONFLICT(key) DO UPDATE SET value = excluded.value",
                (key, value),
            )

    def get_sh_keywords(self) -> tuple[str, ...]:
        raw = self.get_setting("sh_keywords", ", ".join(DEFAULT_SH_KEYWORDS))
        return parse_sh_keywords(raw)

    def set_sh_keywords(self, raw_keywords: str) -> tuple[str, ...]:
        parsed = parse_sh_keywords(raw_keywords)
        self.set_setting("sh_keywords", ", ".join(parsed))
        return parsed

    # ---------------- Weeks ----------------

    def upsert_week(
        self,
        week_number: int,
        monday_date: dt.date,
        month_year: int | None = None,
        month_num: int | None = None,
    ) -> WeekRecord:
        if week_number < 1:
            raise ValueError("Số tuần phải lớn hơn hoặc bằng 1.")
        if month_year is None or month_num is None:
            m_year, m_num, m_label = default_month_for_monday(monday_date)
        else:
            m_year, m_num = int(month_year), int(month_num)
            m_label = f"Tháng {m_num} năm {m_year}"
        now_iso = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self._connect() as conn:
            conn.execute(
                """
                INSERT INTO weeks(week_number, monday_date, month_label, month_year, month_num, updated_at)
                VALUES(?, ?, ?, ?, ?, ?)
                ON CONFLICT(week_number) DO UPDATE SET
                    monday_date = excluded.monday_date,
                    month_label = excluded.month_label,
                    month_year  = excluded.month_year,
                    month_num   = excluded.month_num,
                    updated_at  = excluded.updated_at
                """,
                (week_number, monday_date.isoformat(), m_label, m_year, m_num, now_iso),
            )
        return WeekRecord(
            week_number=week_number,
            monday_date=monday_date.isoformat(),
            month_label=m_label,
            month_year=m_year,
            month_num=m_num,
            updated_at=now_iso,
        )

    def get_week(self, week_number: int) -> WeekRecord | None:
        with self._connect() as conn:
            row = conn.execute(
                "SELECT * FROM weeks WHERE week_number = ?", (week_number,)
            ).fetchone()
            if not row:
                return None
            return WeekRecord(
                week_number=row["week_number"],
                monday_date=row["monday_date"],
                month_label=row["month_label"],
                month_year=row["month_year"],
                month_num=row["month_num"],
                updated_at=row["updated_at"],
            )

    def list_weeks(self) -> list[WeekRecord]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT * FROM weeks ORDER BY monday_date ASC, week_number ASC"
            ).fetchall()
            return [
                WeekRecord(
                    week_number=r["week_number"],
                    monday_date=r["monday_date"],
                    month_label=r["month_label"],
                    month_year=r["month_year"],
                    month_num=r["month_num"],
                    updated_at=r["updated_at"],
                )
                for r in rows
            ]

    def delete_week(self, week_number: int) -> None:
        with self._connect() as conn:
            conn.execute("DELETE FROM weeks WHERE week_number = ?", (week_number,))

    # ---------------- Source Slots ----------------

    def _update_teacher_catalog(self, conn: sqlite3.Connection, parsed_tkb: ParsedTKB) -> None:
        """Lưu danh mục đầy đủ giáo viên theo đúng thứ tự trong file .TKB (kể cả GV chưa có tiết)."""
        catalog = parsed_tkb.teacher_catalog
        if not catalog and parsed_tkb.teachers:
            seen: set[str] = set()
            catalog = []
            for t_name, t_code in parsed_tkb.teachers:
                norm = normalize_teacher_name(t_name)
                if not norm or norm in seen:
                    continue
                seen.add(norm)
                catalog.append(
                    {
                        "order_index": len(catalog) + 1,
                        "teacher_name": norm,
                        "teacher_code": t_code,
                        "department": "",
                    }
                )
        if not catalog:
            return

        # Gom môn chuyên môn đã dạy trong file này để điền sẵn cho cột Môn dạy
        file_subjects: dict[str, list[str]] = defaultdict(list)
        sh_kw = self.get_sh_keywords()
        for sl in parsed_tkb.slots:
            if not is_sinh_hoat_subject(sl.subject_name, sl.subject_code, sh_kw):
                tn = normalize_teacher_name(sl.teacher_name)
                if sl.subject_name not in file_subjects[tn]:
                    file_subjects[tn].append(sl.subject_name)

        existing_rows = {
            r["teacher_name"]: dict(r)
            for r in conn.execute("SELECT * FROM teacher_catalog").fetchall()
        }

        for entry in catalog:
            tname = normalize_teacher_name(entry["teacher_name"])
            if not tname:
                continue
            order_idx = int(entry["order_index"])
            tcode = entry.get("teacher_code", "")
            dept = entry.get("department", "")

            old = existing_rows.get(tname)
            merged_subjs: list[str] = []
            if old and old.get("known_subjects"):
                for s in old["known_subjects"].split(","):
                    s_clean = normalize_teacher_name(s)
                    if s_clean and s_clean not in merged_subjs:
                        merged_subjs.append(s_clean)
            for s in file_subjects.get(tname, []):
                if s not in merged_subjs:
                    merged_subjs.append(s)

            final_dept = dept or (old["department"] if old else "")
            final_code = tcode or (old["teacher_code"] if old else "")
            conn.execute(
                """
                INSERT INTO teacher_catalog(teacher_name, order_index, teacher_code, department, known_subjects)
                VALUES(?, ?, ?, ?, ?)
                ON CONFLICT(teacher_name) DO UPDATE SET
                    order_index    = excluded.order_index,
                    teacher_code   = excluded.teacher_code,
                    department     = excluded.department,
                    known_subjects = excluded.known_subjects
                """,
                (tname, order_idx, final_code, final_dept, ", ".join(merged_subjs)),
            )

    def get_teacher_catalog(self) -> list[dict]:
        """Trả về danh mục giáo viên đầy đủ sắp xếp đúng thứ tự trong file .TKB."""
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT teacher_name, order_index, teacher_code, department, known_subjects "
                "FROM teacher_catalog ORDER BY order_index ASC, teacher_name ASC"
            ).fetchall()
            return [dict(r) for r in rows]

    def upsert_source_slot(
        self,
        week_number: int,
        slot_label: str,
        parsed_tkb: ParsedTKB,
        inherited_from_week: int | None = None,
    ) -> bool:
        """Lưu hoặc thay thế mảnh nguồn (week_number, slot_label).

        Trả về True nếu thay thế mảnh đã có, False nếu thêm mảnh mới.
        """
        clean_label = normalize_teacher_name(slot_label)
        if not clean_label:
            raise ValueError("Nhãn mảnh nguồn không được để trống.")
        payload = json.dumps([s.to_dict() for s in parsed_tkb.slots], ensure_ascii=False)
        now_str = dt.datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        with self._connect() as conn:
            self._update_teacher_catalog(conn, parsed_tkb)
            existing = conn.execute(
                "SELECT id FROM source_slots WHERE week_number = ? AND slot_label = ?",
                (week_number, clean_label),
            ).fetchone()
            replaced = existing is not None
            conn.execute(
                """
                INSERT INTO source_slots(
                    week_number, slot_label, original_filename, parsed_json,
                    total_slots, uploaded_at, inherited_from_week
                )
                VALUES(?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(week_number, slot_label) DO UPDATE SET
                    original_filename   = excluded.original_filename,
                    parsed_json         = excluded.parsed_json,
                    total_slots         = excluded.total_slots,
                    uploaded_at         = excluded.uploaded_at,
                    inherited_from_week = excluded.inherited_from_week
                """,
                (
                    week_number,
                    clean_label,
                    parsed_tkb.filename,
                    payload,
                    len(parsed_tkb.slots),
                    now_str,
                    inherited_from_week,
                ),
            )
            return replaced

    def get_source_slots(self, week_number: int) -> list[SourceSlotRecord]:
        with self._connect() as conn:
            rows = conn.execute(
                "SELECT * FROM source_slots WHERE week_number = ? ORDER BY slot_label ASC",
                (week_number,),
            ).fetchall()
            records: list[SourceSlotRecord] = []
            for r in rows:
                raw_list = json.loads(r["parsed_json"])
                slots = [ScheduleSlot.from_dict(item) for item in raw_list]
                records.append(
                    SourceSlotRecord(
                        week_number=r["week_number"],
                        slot_label=r["slot_label"],
                        original_filename=r["original_filename"],
                        total_slots=r["total_slots"],
                        uploaded_at=r["uploaded_at"],
                        inherited_from_week=r["inherited_from_week"],
                        slots=slots,
                    )
                )
            return records

    def delete_source_slot(self, week_number: int, slot_label: str) -> None:
        with self._connect() as conn:
            conn.execute(
                "DELETE FROM source_slots WHERE week_number = ? AND slot_label = ?",
                (week_number, normalize_teacher_name(slot_label)),
            )

    def find_latest_prior_week_with_slots(self, target_week_number: int) -> WeekRecord | None:
        """Tìm tuần gần nhất có mảnh nguồn (ưu tiên tuần có số nhỏ hơn target_week_number)."""
        with self._connect() as conn:
            row = conn.execute(
                """
                SELECT w.* FROM weeks w
                WHERE w.week_number < ?
                  AND EXISTS (SELECT 1 FROM source_slots s WHERE s.week_number = w.week_number)
                ORDER BY w.week_number DESC
                LIMIT 1
                """,
                (target_week_number,),
            ).fetchone()
            if not row:
                row = conn.execute(
                    """
                    SELECT w.* FROM weeks w
                    WHERE w.week_number != ?
                      AND EXISTS (SELECT 1 FROM source_slots s WHERE s.week_number = w.week_number)
                    ORDER BY w.monday_date DESC, w.week_number DESC
                    LIMIT 1
                    """,
                    (target_week_number,),
                ).fetchone()
            if not row:
                return None
            return WeekRecord(
                week_number=row["week_number"],
                monday_date=row["monday_date"],
                month_label=row["month_label"],
                month_year=row["month_year"],
                month_num=row["month_num"],
                updated_at=row["updated_at"],
            )

    def inherit_slots_from_week(
        self,
        target_week_number: int,
        source_week_number: int,
        overwrite_existing: bool = False,
    ) -> list[str]:
        """Kế thừa toàn bộ mảnh nguồn từ source_week_number sang target_week_number.

        Trả về danh sách nhãn mảnh nguồn đã được sao chép.
        """
        src_slots = self.get_source_slots(source_week_number)
        if not src_slots:
            return []
        existing_labels = {s.slot_label for s in self.get_source_slots(target_week_number)}
        copied: list[str] = []
        now_str = dt.datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        with self._connect() as conn:
            for src in src_slots:
                if src.slot_label in existing_labels and not overwrite_existing:
                    continue
                payload = json.dumps([s.to_dict() for s in src.slots], ensure_ascii=False)
                conn.execute(
                    """
                    INSERT INTO source_slots(
                        week_number, slot_label, original_filename, parsed_json,
                        total_slots, uploaded_at, inherited_from_week
                    )
                    VALUES(?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(week_number, slot_label) DO UPDATE SET
                        original_filename   = excluded.original_filename,
                        parsed_json         = excluded.parsed_json,
                        total_slots         = excluded.total_slots,
                        uploaded_at         = excluded.uploaded_at,
                        inherited_from_week = excluded.inherited_from_week
                    """,
                    (
                        target_week_number,
                        src.slot_label,
                        src.original_filename,
                        payload,
                        src.total_slots,
                        now_str,
                        source_week_number,
                    ),
                )
                copied.append(src.slot_label)
        return copied

    # ---------------- Adjustments (Dạy thay / Trừ giờ / Cộng giờ) ----------------

    def add_adjustment(
        self,
        week_number: int,
        adj_type: str,
        absent_teacher: str = "",
        sub_teacher: str = "",
        periods_count: int = 1,
        day: int | None = None,
        period: int | None = None,
        session: str = "",
        class_name: str = "",
        subject_name: str = "",
        reason: str = "",
        source_note: str = "Nhập tay",
    ) -> int:
        """Thêm một phiếu điều chỉnh / dạy thay cho tuần."""
        if adj_type not in ADJ_TYPE_LABELS:
            raise ValueError(f"Loại điều chỉnh không hợp lệ: {adj_type}")
        cnt = int(periods_count)
        if cnt < 1:
            raise ValueError("Số tiết điều chỉnh phải lớn hơn hoặc bằng 1.")

        abs_norm = normalize_teacher_name(absent_teacher)
        sub_norm = normalize_teacher_name(sub_teacher)

        if adj_type == "substitute":
            if not abs_norm or not sub_norm:
                raise ValueError("Dạy thay phải chọn đủ cả Giáo viên nghỉ và Giáo viên dạy thay.")
            if abs_norm == sub_norm:
                raise ValueError("Giáo viên nghỉ và Giáo viên dạy thay không thể là cùng một người.")
        elif adj_type == "deduct_only":
            if not abs_norm:
                raise ValueError("Vui lòng chọn Giáo viên bị trừ giờ.")
            sub_norm = ""
        elif adj_type == "add_only":
            if not sub_norm:
                raise ValueError("Vui lòng chọn Giáo viên được cộng giờ.")
            abs_norm = ""

        now_str = dt.datetime.now().strftime("%d/%m/%Y %H:%M:%S")
        with self._connect() as conn:
            cur = conn.execute(
                """
                INSERT INTO adjustments(
                    week_number, adj_type, day, period, session, class_name, subject_name,
                    absent_teacher, sub_teacher, periods_count, reason, source_note, created_at
                )
                VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    int(week_number),
                    adj_type,
                    int(day) if day is not None else None,
                    int(period) if period is not None else None,
                    normalize_teacher_name(session),
                    normalize_teacher_name(class_name),
                    normalize_teacher_name(subject_name),
                    abs_norm,
                    sub_norm,
                    cnt,
                    normalize_teacher_name(reason),
                    normalize_teacher_name(source_note) or "Nhập tay",
                    now_str,
                ),
            )
            return int(cur.lastrowid)

    def get_adjustments(self, week_number: int) -> list[AdjustmentRecord]:
        with self._connect() as conn:
            rows = conn.execute(
                """
                SELECT * FROM adjustments
                WHERE week_number = ?
                ORDER BY COALESCE(day, 99) ASC, COALESCE(period, 99) ASC, id ASC
                """,
                (int(week_number),),
            ).fetchall()
            return [
                AdjustmentRecord(
                    id=r["id"],
                    week_number=r["week_number"],
                    adj_type=r["adj_type"],
                    day=r["day"],
                    period=r["period"],
                    session=r["session"],
                    class_name=r["class_name"],
                    subject_name=r["subject_name"],
                    absent_teacher=r["absent_teacher"],
                    sub_teacher=r["sub_teacher"],
                    periods_count=r["periods_count"],
                    reason=r["reason"],
                    source_note=r["source_note"],
                    created_at=r["created_at"],
                )
                for r in rows
            ]

    def delete_adjustment(self, adj_id: int) -> None:
        with self._connect() as conn:
            conn.execute("DELETE FROM adjustments WHERE id = ?", (int(adj_id),))

    def clear_adjustments(self, week_number: int) -> None:
        with self._connect() as conn:
            conn.execute("DELETE FROM adjustments WHERE week_number = ?", (int(week_number),))

    def get_teacher_week_slots(
        self,
        week_number: int,
        teacher_name: str,
        sh_keywords: Sequence[str] | None = None,
        exclude_sh: bool = True,
    ) -> list[dict]:
        """Lấy danh sách các ô tiết dạy của 1 giáo viên trong tuần (mặc định loại trừ tiết Sinh hoạt)."""
        norm_t = normalize_teacher_name(teacher_name)
        keywords = tuple(sh_keywords) if sh_keywords is not None else self.get_sh_keywords()
        result: list[dict] = []
        for sr in self.get_source_slots(week_number):
            lbl_low = sr.slot_label.casefold()
            session = "Sáng" if "sáng" in lbl_low or "sang" in lbl_low else (
                "Chiều" if "chiều" in lbl_low or "chieu" in lbl_low else ""
            )
            for s in sr.slots:
                if normalize_teacher_name(s.teacher_name) != norm_t:
                    continue
                if exclude_sh and is_sinh_hoat_subject(s.subject_name, s.subject_code, keywords):
                    continue
                result.append(
                    {
                        "slot_label": sr.slot_label,
                        "session": session,
                        "day": s.day,
                        "period": s.period,
                        "class_name": s.class_name,
                        "subject_name": s.subject_name,
                        "subject_code": s.subject_code,
                    }
                )
        result.sort(key=lambda x: (x["day"], x["period"], x["session"], x["class_name"]))
        return result

    def check_substitute_conflict(
        self,
        week_number: int,
        sub_teacher: str,
        day: int | None,
        period: int | None,
        session: str = "",
    ) -> list[str]:
        """Kiểm tra giáo viên dạy thay có bị trùng giờ dạy trên TKB tuần hoặc phiếu dạy thay khác không."""
        if not sub_teacher or day is None or period is None:
            return []
        norm_sub = normalize_teacher_name(sub_teacher)
        sess_low = session.casefold().strip()
        conflicts: list[str] = []

        # 1. Kiểm tra trùng giờ với lịch TKB của chính GV dạy thay
        for item in self.get_teacher_week_slots(week_number, norm_sub, exclude_sh=False):
            if item["day"] != day or item["period"] != period:
                continue
            item_sess = item["session"].casefold().strip()
            # Nếu biết rõ cả 2 buổi và khác buổi (Sáng vs Chiều) -> không trùng
            if sess_low and item_sess and sess_low != item_sess:
                continue
            buoi_txt = f" ({item['session']})" if item["session"] else f" [{item['slot_label']}]"
            conflicts.append(
                f"Trùng TKB: {norm_sub} đang dạy {item['subject_name']} lớp {item['class_name']} "
                f"tại T{day}-t{period}{buoi_txt}."
            )

        # 2. Kiểm tra trùng giờ với phiếu dạy thay đã nhập trước đó trong cùng tuần
        for adj in self.get_adjustments(week_number):
            if adj.sub_teacher != norm_sub:
                continue
            if adj.day != day or adj.period != period:
                continue
            adj_sess = adj.session.casefold().strip()
            if sess_low and adj_sess and sess_low != adj_sess:
                continue
            conflicts.append(
                f"Trùng phiếu dạy thay khác: {norm_sub} đã được phân dạy thay "
                f"({adj.context_tag or f'T{day}-t{period}'})."
            )

        return conflicts

    # ---------------- Aggregation & Audit ----------------

    def aggregate_week(
        self,
        week_number: int,
        sh_keywords: Sequence[str] | None = None,
        sync_time_str: str | None = None,
    ) -> dict:
        """Tổng hợp toàn bộ tiết thực dạy, trừ tiết Sinh hoạt và tạo dữ liệu đối chiếu cho 1 tuần."""
        week = self.get_week(week_number)
        if week is None:
            raise ValueError(f"Chưa có thông tin Tuần {week_number} trong cơ sở dữ liệu.")

        keywords = tuple(sh_keywords) if sh_keywords is not None else self.get_sh_keywords()
        source_records = self.get_source_slots(week_number)
        adjustments = self.get_adjustments(week_number)
        synced_at = sync_time_str or dt.datetime.now().strftime("%d/%m/%Y %H:%M")

        # Gom theo giáo viên (tên đã chuẩn hóa NFC + khoảng trắng; TUYỆT ĐỐI không fuzzy merge)
        teacher_subjects: dict[str, list[str]] = defaultdict(list)
        teacher_all_slots: dict[str, list[ScheduleSlot]] = defaultdict(list)
        # (teacher_name, slot_label) -> list[ScheduleSlot]
        teacher_by_source: dict[tuple[str, str], list[ScheduleSlot]] = defaultdict(list)

        for sr in source_records:
            for slot in sr.slots:
                tname = normalize_teacher_name(slot.teacher_name)
                teacher_all_slots[tname].append(slot)
                teacher_by_source[(tname, sr.slot_label)].append(slot)
                if not is_sinh_hoat_subject(slot.subject_name, slot.subject_code, keywords):
                    if slot.subject_name not in teacher_subjects[tname]:
                        teacher_subjects[tname].append(slot.subject_name)

        # Gom các phiếu điều chỉnh / dạy thay theo giáo viên bị trừ và giáo viên được cộng
        adj_deduct_by_teacher: dict[str, list[AdjustmentRecord]] = defaultdict(list)
        adj_add_by_teacher: dict[str, list[AdjustmentRecord]] = defaultdict(list)
        extra_adj_teachers: set[str] = set()
        adjustment_rows: list[dict] = []

        for adj in adjustments:
            if adj.absent_teacher:
                adj_deduct_by_teacher[adj.absent_teacher].append(adj)
                extra_adj_teachers.add(adj.absent_teacher)
            if adj.sub_teacher:
                adj_add_by_teacher[adj.sub_teacher].append(adj)
                extra_adj_teachers.add(adj.sub_teacher)
            adjustment_rows.append(
                {
                    "id": adj.id,
                    "week_label": f"Tuần {week.week_number}",
                    "monday_date": week.monday_display,
                    "month_label": week.month_label,
                    "type_label": adj.type_label,
                    "adj_type": adj.adj_type,
                    "time_display": adj.time_display,
                    "class_name": adj.class_name,
                    "subject_name": adj.subject_name,
                    "absent_teacher": adj.absent_teacher,
                    "sub_teacher": adj.sub_teacher,
                    "periods_count": adj.periods_count,
                    "reason": adj.reason,
                    "source_note": adj.source_note,
                }
            )

        # Xây dựng thứ tự giáo viên chuẩn theo đúng danh mục TKB (kể cả GV không có tiết tuần này)
        catalog_rows = self.get_teacher_catalog()
        catalog_by_name = {c["teacher_name"]: c for c in catalog_rows}

        ordered_teacher_names: list[str] = []
        seen_names: set[str] = set()
        for c in catalog_rows:
            tn = c["teacher_name"]
            if tn not in seen_names:
                seen_names.add(tn)
                ordered_teacher_names.append(tn)
        for tn in sorted(set(teacher_all_slots.keys()) | extra_adj_teachers, key=lambda x: x.casefold()):
            if tn not in seen_names:
                seen_names.add(tn)
                ordered_teacher_names.append(tn)

        teacher_rows: list[dict] = []
        detail_rows: list[dict] = []

        for stt, tname in enumerate(ordered_teacher_names, start=1):
            all_slots = teacher_all_slots.get(tname, [])
            cat_info = catalog_by_name.get(tname, {})
            subjs = teacher_subjects.get(tname, [])
            if subjs:
                subjects_str = ", ".join(subjs)
            elif all_slots:
                # Chỉ dạy tiết Sinh hoạt trong tuần này
                subjs_in_slots = []
                for s in all_slots:
                    if s.subject_name not in subjs_in_slots:
                        subjs_in_slots.append(s.subject_name)
                subjects_str = cat_info.get("known_subjects") or ", ".join(subjs_in_slots)
            else:
                # Giáo viên có 0 tiết TKB tuần này: lấy môn chuyên môn đã biết hoặc Tổ chuyên môn từ TKB
                subjects_str = cat_info.get("known_subjects") or cat_info.get("department") or ""

            total_tkb = len(all_slots)
            sh_deducted = sum(
                1 for s in all_slots if is_sinh_hoat_subject(s.subject_name, s.subject_code, keywords)
            )
            base_taught = total_tkb - sh_deducted

            deduct_list = adj_deduct_by_teacher.get(tname, [])
            add_list = adj_add_by_teacher.get(tname, [])
            adj_deducted = sum(a.periods_count for a in deduct_list)
            adj_added = sum(a.periods_count for a in add_list)
            adj_net = adj_added - adj_deducted
            actual_taught = max(0, base_taught + adj_net)
            if adj_added > 0 and adj_deducted > 0:
                adj_status = "mixed"
            elif adj_added > 0:
                adj_status = "added"
            elif adj_deducted > 0:
                adj_status = "deducted"
            else:
                adj_status = "none"

            # Phân bổ theo từng file TKB nguồn
            source_breakdown: list[dict] = []
            note_lines: list[str] = [f"Nguồn TKB {week.week_header}:"]
            breakdown_parts: list[str] = []

            for sr in source_records:
                src_slots = teacher_by_source.get((tname, sr.slot_label))
                if not src_slots:
                    continue
                src_tkb = len(src_slots)
                src_sh = sum(
                    1
                    for s in src_slots
                    if is_sinh_hoat_subject(s.subject_name, s.subject_code, keywords)
                )
                src_actual = src_tkb - src_sh
                src_detail = _format_schedule_detail(src_slots, keywords)

                src_subjs: list[str] = []
                for s in src_slots:
                    if not is_sinh_hoat_subject(s.subject_name, s.subject_code, keywords):
                        if s.subject_name not in src_subjs:
                            src_subjs.append(s.subject_name)
                src_subjs_str = ", ".join(src_subjs) if src_subjs else subjects_str

                source_breakdown.append(
                    {
                        "slot_label": sr.slot_label,
                        "original_filename": sr.original_filename,
                        "tkb_count": src_tkb,
                        "sh_count": src_sh,
                        "actual_count": src_actual,
                        "schedule_detail": src_detail,
                    }
                )
                note_lines.append(
                    f"- {sr.original_filename}: {src_actual} tiết ({src_tkb} TKB - {src_sh} SH)"
                )
                breakdown_parts.append(
                    f"{sr.original_filename}: {src_actual} tiết ({src_tkb} TKB - {src_sh} SH)"
                )
                detail_rows.append(
                    {
                        "week_label": f"Tuần {week.week_number}",
                        "monday_date": week.monday_display,
                        "month_label": week.month_label,
                        "teacher_name": tname,
                        "subjects": src_subjs_str,
                        "slot_label": sr.slot_label,
                        "original_filename": sr.original_filename,
                        "tkb_count": src_tkb,
                        "sh_count": src_sh,
                        "actual_count": src_actual,
                        "schedule_detail": src_detail,
                    }
                )

            # Thêm phần Điều chỉnh / Dạy thay vào ghi chú ô, bảng phân bổ và Chi tiết đối chiếu
            if deduct_list or add_list:
                note_lines.append("Điều chỉnh / Dạy thay:")
                for a in deduct_list:
                    ctx = f" ({a.context_tag})" if a.context_tag else ""
                    if a.adj_type == "substitute":
                        desc = f"Nhờ {a.sub_teacher} dạy thay{ctx}: -{a.periods_count} tiết"
                    else:
                        rs = f" — {a.reason}" if a.reason else ""
                        desc = f"Trừ giờ nghỉ{ctx}{rs}: -{a.periods_count} tiết"
                    note_lines.append(f"- {desc}")
                    breakdown_parts.append(desc)
                    detail_rows.append(
                        {
                            "week_label": f"Tuần {week.week_number}",
                            "monday_date": week.monday_display,
                            "month_label": week.month_label,
                            "teacher_name": tname,
                            "subjects": a.subject_name or subjects_str,
                            "slot_label": "Điều chỉnh",
                            "original_filename": a.source_note or "Dạy thay / Điều chỉnh",
                            "tkb_count": 0,
                            "sh_count": 0,
                            "actual_count": -a.periods_count,
                            "schedule_detail": desc + (f" ({a.reason})" if a.reason and a.adj_type == "substitute" else ""),
                        }
                    )
                for a in add_list:
                    ctx = f" ({a.context_tag})" if a.context_tag else ""
                    if a.adj_type == "substitute":
                        desc = f"Dạy thay {a.absent_teacher}{ctx}: +{a.periods_count} tiết"
                    else:
                        rs = f" — {a.reason}" if a.reason else ""
                        desc = f"Cộng giờ dạy bù/tăng tiết{ctx}{rs}: +{a.periods_count} tiết"
                    note_lines.append(f"+ {desc}")
                    breakdown_parts.append(desc)
                    detail_rows.append(
                        {
                            "week_label": f"Tuần {week.week_number}",
                            "monday_date": week.monday_display,
                            "month_label": week.month_label,
                            "teacher_name": tname,
                            "subjects": a.subject_name or subjects_str,
                            "slot_label": "Điều chỉnh",
                            "original_filename": a.source_note or "Dạy thay / Điều chỉnh",
                            "tkb_count": 0,
                            "sh_count": 0,
                            "actual_count": a.periods_count,
                            "schedule_detail": desc + (f" ({a.reason})" if a.reason and a.adj_type == "substitute" else ""),
                        }
                    )

            note_lines.append(f"Tổng thực dạy: {actual_taught} tiết")
            has_activity = actual_taught > 0 or adj_deducted > 0 or adj_added > 0
            cell_note = "\n".join(note_lines) if has_activity else ""

            teacher_rows.append(
                {
                    "stt": stt,
                    "tkb_order": stt,
                    "teacher_name": tname,
                    "subjects": subjects_str,
                    "department": cat_info.get("department", ""),
                    "total_tkb": total_tkb,
                    "sh_deducted": sh_deducted,
                    "adj_deducted": adj_deducted,
                    "adj_added": adj_added,
                    "adj_net": adj_net,
                    "adj_status": adj_status,
                    "actual_taught": actual_taught,
                    "source_breakdown": source_breakdown,
                    "breakdown_text": "\n".join(breakdown_parts),
                    "cell_note": cell_note,
                    "full_schedule_detail": _format_schedule_detail(all_slots, keywords),
                }
            )

        # Ghi chú ô tiêu đề cột tuần
        header_note_lines = [f"Danh sách file .TKB nguồn ({week.week_header}):"]
        for sr in source_records:
            inh = f" [kế thừa Tuần {sr.inherited_from_week}]" if sr.inherited_from_week else ""
            header_note_lines.append(
                f"- [{sr.slot_label}] {sr.original_filename} ({sr.total_slots} tiết TKB){inh}"
            )
        if adjustments:
            header_note_lines.append(f"- Có {len(adjustments)} phiếu dạy thay / điều chỉnh giờ")
        header_note_lines.append(f"Đồng bộ lúc: {synced_at}")
        week_header_note = "\n".join(header_note_lines)

        similar_warnings = find_similar_teacher_names(
            [row["teacher_name"] for row in teacher_rows], max_distance=2
        )

        return {
            "week": week,
            "source_slots": source_records,
            "adjustments": adjustments,
            "adjustment_rows": adjustment_rows,
            "sh_keywords": keywords,
            "synced_at": synced_at,
            "week_header_note": week_header_note,
            "teachers": teacher_rows,
            "detail_rows": detail_rows,
            "similar_name_warnings": similar_warnings,
            "summary_totals": {
                "teacher_count": len(teacher_rows),
                "active_teacher_count": sum(
                    1 for r in teacher_rows if r["total_tkb"] > 0 or r["adj_added"] > 0 or r["adj_deducted"] > 0
                ),
                "source_count": len(source_records),
                "adjustment_count": len(adjustments),
                "total_tkb": sum(r["total_tkb"] for r in teacher_rows),
                "total_sh": sum(r["sh_deducted"] for r in teacher_rows),
                "total_adj_net": sum(r["adj_net"] for r in teacher_rows),
                "total_actual": sum(r["actual_taught"] for r in teacher_rows),
            },
        }

    # ---------------- Cloud State Snapshot (_TKB_LuuVet) ----------------

    def export_state_rows(self, max_chunk_chars: int = 38000) -> list[list]:
        """Xuất toàn bộ trạng thái (tuần, mảnh nguồn, danh mục GV, cài đặt chung)
        thành các dòng nén zlib+base64 (tự chia chunk <= 38.000 ký tự/ô) để lưu vào sheet ẩn _TKB_LuuVet.
        KHÔNG xuất gas_url hay api_secret ra bảng tính.
        """
        rows: list[list] = []

        def _compress_chunks(obj: object) -> list[str]:
            raw = json.dumps(obj, ensure_ascii=False, separators=(",", ":")).encode("utf-8")
            b64 = base64.b64encode(zlib.compress(raw, level=6)).decode("ascii")
            if not b64:
                return [""]
            return [b64[i : i + max_chunk_chars] for i in range(0, len(b64), max_chunk_chars)]

        # 1. Cài đặt nghiệp vụ (sh_keywords, week1_monday)
        meta_settings = {
            "sh_keywords": self.get_setting("sh_keywords", ", ".join(DEFAULT_SH_KEYWORDS)),
            "week1_monday": self.get_setting("week1_monday", "2026-08-24"),
        }
        rows.append(["META", "settings", "", 0, json.dumps(meta_settings, ensure_ascii=False), ""])

        # 2. Danh mục giáo viên chuẩn thứ tự TKB
        catalog = self.get_teacher_catalog()
        if catalog:
            for idx, chunk in enumerate(_compress_chunks(catalog)):
                rows.append(["META", "catalog", "", idx, json.dumps({"count": len(catalog)}), chunk])

        # 3. Các tuần
        weeks = self.list_weeks()
        for w in weeks:
            w_meta = {
                "week_number": w.week_number,
                "monday_date": w.monday_date,
                "month_label": w.month_label,
                "month_year": w.month_year,
                "month_num": w.month_num,
                "updated_at": w.updated_at,
            }
            rows.append(["WEEK", str(w.week_number), "", 0, json.dumps(w_meta, ensure_ascii=False), ""])

        # 4. Các mảnh nguồn của từng tuần (nén gọn các ô tiết)
        for w in weeks:
            for sr in self.get_source_slots(w.week_number):
                compact_slots = [
                    [
                        s.class_name,
                        s.day,
                        s.period,
                        s.subject_id,
                        s.subject_name,
                        s.subject_code,
                        s.teacher_id,
                        s.teacher_name,
                        s.teacher_code,
                    ]
                    for s in sr.slots
                ]
                s_meta = {
                    "original_filename": sr.original_filename,
                    "total_slots": sr.total_slots,
                    "uploaded_at": sr.uploaded_at,
                    "inherited_from_week": sr.inherited_from_week,
                }
                s_meta_str = json.dumps(s_meta, ensure_ascii=False)
                for idx, chunk in enumerate(_compress_chunks(compact_slots)):
                    rows.append(
                        [
                            "SLOT",
                            str(w.week_number),
                            sr.slot_label,
                            idx,
                            s_meta_str if idx == 0 else "",
                            chunk,
                        ]
                    )

        # 5. Các phiếu điều chỉnh / dạy thay của từng tuần
        for w in weeks:
            adjs = self.get_adjustments(w.week_number)
            if not adjs:
                continue
            compact_adjs = [
                {
                    "adj_type": a.adj_type,
                    "day": a.day,
                    "period": a.period,
                    "session": a.session,
                    "class_name": a.class_name,
                    "subject_name": a.subject_name,
                    "absent_teacher": a.absent_teacher,
                    "sub_teacher": a.sub_teacher,
                    "periods_count": a.periods_count,
                    "reason": a.reason,
                    "source_note": a.source_note,
                    "created_at": a.created_at,
                }
                for a in adjs
            ]
            for idx, chunk in enumerate(_compress_chunks(compact_adjs)):
                rows.append(
                    [
                        "ADJ",
                        str(w.week_number),
                        "",
                        idx,
                        json.dumps({"count": len(adjs)}) if idx == 0 else "",
                        chunk,
                    ]
                )

        return rows

    def import_state_rows(self, rows: list[list]) -> dict:
        """Nạp lại toàn bộ trạng thái từ sheet ẩn _TKB_LuuVet vào SQLite cục bộ.
        Bảo toàn gas_url và api_secret đang lưu cục bộ.
        """
        if not rows:
            return {"weeks": 0, "slots": 0, "teachers": 0}

        def _decompress_chunks(chunk_map: dict[int, str]) -> object:
            b64 = "".join(chunk_map[k] for k in sorted(chunk_map.keys()))
            raw = zlib.decompress(base64.b64decode(b64.encode("ascii")))
            return json.loads(raw.decode("utf-8"))

        settings_meta: dict = {}
        catalog_chunks: dict[int, str] = {}
        weeks_list: list[dict] = []
        slot_metas: dict[tuple[int, str], dict] = {}
        slot_chunks: dict[tuple[int, str], dict[int, str]] = defaultdict(dict)
        adj_chunks: dict[int, dict[int, str]] = defaultdict(dict)

        for r in rows:
            if len(r) < 6:
                continue
            r_type, key1, key2, chunk_idx, meta_str, chunk_data = (
                str(r[0]).strip(),
                str(r[1]).strip(),
                str(r[2]).strip(),
                int(r[3] or 0),
                str(r[4] or ""),
                str(r[5] or ""),
            )
            if r_type == "META" and key1 == "settings" and meta_str:
                settings_meta = json.loads(meta_str)
            elif r_type == "META" and key1 == "catalog":
                catalog_chunks[chunk_idx] = chunk_data
            elif r_type == "WEEK" and meta_str:
                weeks_list.append(json.loads(meta_str))
            elif r_type == "SLOT" and key1 and key2:
                k = (int(key1), key2)
                if chunk_idx == 0 and meta_str:
                    slot_metas[k] = json.loads(meta_str)
                slot_chunks[k][chunk_idx] = chunk_data
            elif r_type == "ADJ" and key1:
                adj_chunks[int(key1)][chunk_idx] = chunk_data

        catalog_items: list[dict] = (
            _decompress_chunks(catalog_chunks) if catalog_chunks else []  # type: ignore[assignment]
        )

        with self._connect() as conn:
            # Cập nhật cài đặt nghiệp vụ (giữ nguyên gas_url, api_secret cục bộ)
            for k in ("sh_keywords", "week1_monday"):
                if k in settings_meta and settings_meta[k]:
                    conn.execute(
                        "INSERT INTO settings(key, value) VALUES(?, ?) "
                        "ON CONFLICT(key) DO UPDATE SET value = excluded.value",
                        (k, str(settings_meta[k])),
                    )

            conn.execute("DELETE FROM adjustments")
            conn.execute("DELETE FROM source_slots")
            conn.execute("DELETE FROM weeks")
            conn.execute("DELETE FROM teacher_catalog")

            for entry in catalog_items:
                conn.execute(
                    """
                    INSERT INTO teacher_catalog(teacher_name, order_index, teacher_code, department, known_subjects)
                    VALUES(?, ?, ?, ?, ?)
                    """,
                    (
                        normalize_teacher_name(entry["teacher_name"]),
                        int(entry["order_index"]),
                        str(entry.get("teacher_code", "")),
                        str(entry.get("department", "")),
                        str(entry.get("known_subjects", "")),
                    ),
                )

            for w in weeks_list:
                conn.execute(
                    """
                    INSERT INTO weeks(week_number, monday_date, month_label, month_year, month_num, updated_at)
                    VALUES(?, ?, ?, ?, ?, ?)
                    """,
                    (
                        int(w["week_number"]),
                        str(w["monday_date"]),
                        str(w["month_label"]),
                        int(w["month_year"]),
                        int(w["month_num"]),
                        str(w.get("updated_at", "")),
                    ),
                )

            restored_slots = 0
            for (w_num, slot_label), chunks in slot_chunks.items():
                meta = slot_metas.get((w_num, slot_label), {})
                compact_list = _decompress_chunks(chunks)
                full_slots = [
                    {
                        "class_name": item[0],
                        "day": int(item[1]),
                        "period": int(item[2]),
                        "subject_id": int(item[3]),
                        "subject_name": item[4],
                        "subject_code": item[5],
                        "teacher_id": int(item[6]),
                        "teacher_raw_name": item[7],
                        "teacher_name": normalize_teacher_name(item[7]),
                        "teacher_code": item[8],
                    }
                    for item in compact_list  # type: ignore[union-attr]
                ]
                conn.execute(
                    """
                    INSERT INTO source_slots(
                        week_number, slot_label, original_filename, parsed_json,
                        total_slots, uploaded_at, inherited_from_week
                    )
                    VALUES(?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        w_num,
                        slot_label,
                        str(meta.get("original_filename", "")),
                        json.dumps(full_slots, ensure_ascii=False),
                        len(full_slots),
                        str(meta.get("uploaded_at", "")),
                        meta.get("inherited_from_week"),
                    ),
                )
                restored_slots += 1

            restored_adjs = 0
            for w_num, chunks in adj_chunks.items():
                adj_list = _decompress_chunks(chunks)
                for a in adj_list:  # type: ignore[union-attr]
                    conn.execute(
                        """
                        INSERT INTO adjustments(
                            week_number, adj_type, day, period, session, class_name, subject_name,
                            absent_teacher, sub_teacher, periods_count, reason, source_note, created_at
                        )
                        VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            w_num,
                            str(a["adj_type"]),
                            a.get("day"),
                            a.get("period"),
                            str(a.get("session", "")),
                            str(a.get("class_name", "")),
                            str(a.get("subject_name", "")),
                            normalize_teacher_name(str(a.get("absent_teacher", ""))),
                            normalize_teacher_name(str(a.get("sub_teacher", ""))),
                            int(a.get("periods_count", 1)),
                            str(a.get("reason", "")),
                            str(a.get("source_note", "Nhập tay")),
                            str(a.get("created_at", "")),
                        ),
                    )
                    restored_adjs += 1

        return {
            "weeks": len(weeks_list),
            "slots": restored_slots,
            "teachers": len(catalog_items),
            "adjustments": restored_adjs,
        }
