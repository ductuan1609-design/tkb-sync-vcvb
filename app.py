"""Ứng dụng web cục bộ (Streamlit) tổng hợp giờ dạy từ file .TKB & đồng bộ Google Trang tính.

Chạy ứng dụng bằng lệnh:
    streamlit run app.py
hoặc nhấp đúp vào file run.bat trên Windows.
"""

from __future__ import annotations

import datetime as dt
import hmac
import os
import pathlib
from typing import Any

import pandas as pd
import streamlit as st

try:
    from dotenv import load_dotenv
except ImportError:  # pragma: no cover - fallback khi chưa cài python-dotenv
    def load_dotenv(*_args: Any, **_kwargs: Any) -> bool:
        return False

from database import ADJ_TYPE_LABELS, TKBDatabase, WeekRecord
from docx_sub_parser import DocxSubParseError, parse_substitution_docx_bytes
from excel_export import build_weekly_excel_bytes
from gas_client import (
    GASSyncError,
    check_gas_connection,
    pull_state_from_sheets,
    push_state_to_sheets,
    sync_week_to_sheets,
)
from tkb_parser import (
    DEFAULT_SH_KEYWORDS,
    ParsedTKB,
    TKBParseError,
    default_month_for_monday,
    parse_tkb_bytes,
    suggest_metadata_from_filename,
)

APP_DIR = pathlib.Path(__file__).resolve().parent
DATA_DIR = APP_DIR / "data"
DB_PATH = DATA_DIR / "tkb_sync.db"

load_dotenv(APP_DIR / ".env")

st.set_page_config(
    page_title="Tổng hợp giờ dạy TKB & Đồng bộ Google Sheets",
    page_icon="📅",
    layout="wide",
)


@st.cache_resource
def get_db() -> TKBDatabase:
    return TKBDatabase(DB_PATH)


def _get_secret_value(key: str) -> str:
    """Đọc cấu hình theo thứ tự ưu tiên: Streamlit Secrets (Cloud) -> biến môi trường (.env)."""
    try:
        if key in st.secrets:
            val = str(st.secrets[key]).strip()
            if val:
                return val
    except Exception:
        pass
    return os.getenv(key, "").strip()


def _get_effective_gas_config(db: TKBDatabase) -> tuple[str, str]:
    secret_url = _get_secret_value("GAS_WEBAPP_URL")
    secret_key = _get_secret_value("API_SECRET")
    url = db.get_setting("gas_url", "").strip() or secret_url
    secret = db.get_setting("api_secret", "").strip() or secret_key
    return url, secret


def _require_login_if_configured() -> bool:
    """Nếu có cấu hình APP_PASSWORD (trên Streamlit Cloud hoặc .env), yêu cầu đăng nhập."""
    expected_pw = _get_secret_value("APP_PASSWORD")
    if not expected_pw:
        return True
    if st.session_state.get("authenticated") is True:
        return True

    st.title("🔐 Đăng nhập Hệ thống Tổng hợp giờ dạy TKB")
    st.caption("Vui lòng nhập mật khẩu nội bộ của bộ phận xếp thời khóa biểu để tiếp tục.")
    with st.form("login_form"):
        entered = st.text_input("Mật khẩu truy cập", type="password")
        submitted = st.form_submit_button("🔓 Đăng nhập", type="primary")
        if submitted:
            if hmac.compare_digest(entered, expected_pw):
                st.session_state["authenticated"] = True
                st.rerun()
            else:
                st.error("❌ Mật khẩu không chính xác. Vui lòng thử lại.")
    return False


def _ensure_cloud_state_loaded(db: TKBDatabase) -> None:
    """Khi mở phiên web mới, tự động nạp dữ liệu mảnh nguồn từ sheet ẩn _TKB_LuuVet trên Google Sheets."""
    if st.session_state.get("cloud_state_checked"):
        return
    st.session_state["cloud_state_checked"] = True

    gas_url, api_secret = _get_effective_gas_config(db)
    if not gas_url or not api_secret:
        return
    try:
        res = pull_state_from_sheets(gas_url, api_secret)
        if res.get("exists") and res.get("rows"):
            summary = db.import_state_rows(res["rows"])
            st.session_state["cloud_status_msg"] = (
                f"☁️ Đã tự đồng bộ kho lưu vết chung: {summary['weeks']} tuần, "
                f"{summary['slots']} mảnh nguồn, {summary['teachers']} GV."
            )
    except GASSyncError:
        # Không chặn người dùng nếu đang chạy ngoại tuyến cục bộ hoặc Code.gs chưa cập nhật action pull_state
        pass


def _push_cloud_state_quiet(db: TKBDatabase) -> str | None:
    """Tự động đẩy bản sao lưu trạng thái mảnh nguồn lên sheet ẩn _TKB_LuuVet (nếu đã cấu hình GAS)."""
    gas_url, api_secret = _get_effective_gas_config(db)
    if not gas_url or not api_secret:
        return None
    try:
        rows = db.export_state_rows()
        push_state_to_sheets(gas_url, api_secret, rows)
        return None
    except GASSyncError as exc:
        return str(exc)


DEFAULT_WEEK1_MONDAY = dt.date(2026, 8, 24)


def _get_week1_monday(db: TKBDatabase) -> dt.date:
    raw = db.get_setting("week1_monday", DEFAULT_WEEK1_MONDAY.isoformat()).strip()
    try:
        return dt.date.fromisoformat(raw)
    except ValueError:
        return DEFAULT_WEEK1_MONDAY


def _compute_monday_for_week(
    week_num: int,
    weeks: list[WeekRecord],
    week1_monday: dt.date,
) -> dt.date:
    """Tính ngày thứ Hai cho Tuần N dựa trên tuần trước gần nhất (hoặc mốc Tuần 1 = 24/08/2026)."""
    prior = [w for w in weeks if w.week_number < week_num]
    if prior:
        ref = max(prior, key=lambda item: item.week_number)
        return ref.monday_dt + dt.timedelta(days=(week_num - ref.week_number) * 7)
    return week1_monday + dt.timedelta(days=(week_num - 1) * 7)


def _sync_sidebar_form_state(
    selected_week_num: int | None,
    weeks: list[WeekRecord],
    week1_monday: dt.date,
) -> None:
    """Đồng bộ giá trị form thanh bên theo tuần vừa chọn (KHÔNG ghi xuống DB)."""
    weeks_by_num = {w.week_number: w for w in weeks}
    if selected_week_num is not None and selected_week_num in weeks_by_num:
        w = weeks_by_num[selected_week_num]
        def_y, def_m, _ = default_month_for_monday(w.monday_dt)
        st.session_state["sb_week_num"] = w.week_number
        st.session_state["sb_monday"] = w.monday_dt
        st.session_state["sb_manual_month"] = (w.month_year != def_y) or (w.month_num != def_m)
        st.session_state["sb_m_num"] = w.month_num
        st.session_state["sb_m_year"] = w.month_year
    else:
        if weeks:
            latest = max(weeks, key=lambda item: item.week_number)
            init_num = latest.week_number + 1
            init_mon = latest.monday_dt + dt.timedelta(days=7)
        else:
            init_num = 1
            init_mon = week1_monday
        def_y, def_m, _ = default_month_for_monday(init_mon)
        st.session_state["sb_week_num"] = init_num
        st.session_state["sb_monday"] = init_mon
        st.session_state["sb_manual_month"] = False
        st.session_state["sb_m_num"] = def_m
        st.session_state["sb_m_year"] = def_y


def _render_sidebar(db: TKBDatabase) -> WeekRecord:
    st.sidebar.title("📅 Quản lý Tuần TKB")

    weeks = db.list_weeks()
    weeks_by_num = {w.week_number: w for w in weeks}
    week1_monday = _get_week1_monday(db)
    choices: list[int | None] = [w.week_number for w in weeks] + [None]

    # Áp dụng lựa chọn tuần mới sau khi bấm Lưu / Sang tuần tiếp theo / Chuyển từ tên file / Xóa tuần
    if "pending_select_week" in st.session_state:
        pending = st.session_state.pop("pending_select_week")
        if pending not in choices:
            pending = choices[-1]
        st.session_state["sidebar_week_selector"] = pending
        _sync_sidebar_form_state(pending, weeks, week1_monday)
        st.session_state["_last_sidebar_week_opt"] = pending
    elif "sidebar_week_selector" not in st.session_state:
        initial_opt: int | None = weeks[-1].week_number if weeks else None
        st.session_state["sidebar_week_selector"] = initial_opt
        _sync_sidebar_form_state(initial_opt, weeks, week1_monday)
        st.session_state["_last_sidebar_week_opt"] = initial_opt
    elif st.session_state["sidebar_week_selector"] not in choices:
        fallback_opt: int | None = weeks[-1].week_number if weeks else None
        st.session_state["sidebar_week_selector"] = fallback_opt
        _sync_sidebar_form_state(fallback_opt, weeks, week1_monday)
        st.session_state["_last_sidebar_week_opt"] = fallback_opt

    selected_opt: int | None = st.sidebar.selectbox(
        "Chọn tuần làm việc",
        options=choices,
        format_func=lambda opt: (
            "➕ Tạo tuần mới..."
            if opt is None
            else f"Tuần {opt} ({weeks_by_num[opt].monday_display})"
        ),
        key="sidebar_week_selector",
    )

    # Chỉ nạp lại form khi người dùng thực sự đổi lựa chọn ở hộp thả xuống
    if st.session_state.get("_last_sidebar_week_opt") != selected_opt:
        _sync_sidebar_form_state(selected_opt, weeks, week1_monday)
        st.session_state["_last_sidebar_week_opt"] = selected_opt

    is_new_mode = selected_opt is None

    def _on_week_num_change() -> None:
        if st.session_state.get("sidebar_week_selector") is None:
            new_n = int(st.session_state["sb_week_num"])
            calc_mon = _compute_monday_for_week(new_n, weeks, week1_monday)
            st.session_state["sb_monday"] = calc_mon
            if not st.session_state.get("sb_manual_month", False):
                cy, cm, _ = default_month_for_monday(calc_mon)
                st.session_state["sb_m_year"] = cy
                st.session_state["sb_m_num"] = cm

    week_num = int(
        st.sidebar.number_input(
            "Số tuần",
            min_value=1,
            max_value=53,
            step=1,
            key="sb_week_num",
            disabled=not is_new_mode,
            on_change=_on_week_num_change,
            help=(
                f"Khi tạo tuần mới, đổi Số tuần sẽ tự tính Ngày thứ Hai nối tiếp từ mốc "
                f"Tuần 1 ({week1_monday.strftime('%d/%m/%Y')})."
            ),
        )
    )
    monday_date: dt.date = st.sidebar.date_input(
        "Ngày thứ Hai đầu tuần",
        min_value=dt.date(2020, 1, 1),
        max_value=dt.date(2035, 12, 31),
        format="DD/MM/YYYY",
        key="sb_monday",
        help="Tự tính theo tuần nối tiếp (vẫn có thể chỉnh tay nếu có tuần nghỉ lễ/Tết).",
    )

    auto_y, auto_m, auto_label = default_month_for_monday(monday_date)
    manual_month = st.sidebar.checkbox(
        "Chỉnh tay tháng tính giờ",
        key="sb_manual_month",
        help=f"Mặc định theo ngày thứ Hai ({monday_date.strftime('%d/%m/%Y')}): {auto_label}.",
    )
    if manual_month:
        c1, c2 = st.sidebar.columns(2)
        m_num = int(c1.number_input("Tháng", min_value=1, max_value=12, step=1, key="sb_m_num"))
        m_year = int(c2.number_input("Năm", min_value=2020, max_value=2100, step=1, key="sb_m_year"))
        month_label = f"Tháng {m_num} năm {m_year}"
    else:
        m_year, m_num, month_label = auto_y, auto_m, auto_label

    st.sidebar.info(
        f"**Gán vào sheet:** `{month_label}`\n\n"
        f"**Tiêu đề cột:** `Tuần {week_num} (từ {monday_date.strftime('%d/%m/%Y')})`"
    )

    save_btn_label = "💾 Lưu / Mở tuần này" if is_new_mode else "💾 Cập nhật thông tin tuần"
    if st.sidebar.button(save_btn_label, width="stretch", type="primary"):
        saved = db.upsert_week(week_num, monday_date, month_year=m_year, month_num=m_num)
        if saved.week_number == 1:
            db.set_setting("week1_monday", saved.monday_date)
        st.session_state["pending_select_week"] = saved.week_number
        st.session_state["sidebar_save_msg"] = f"Đã lưu {saved.week_header} ({saved.month_label})."
        st.rerun()

    # Nút 1-click chạy nối tiếp sang tuần kế tiếp (Tuần 1 = 24/08/2026 -> Tuần 2 = 31/08/2026 -> ...)
    if weeks:
        latest_w = max(weeks, key=lambda item: item.week_number)
        next_num = latest_w.week_number + 1
        next_mon = latest_w.monday_dt + dt.timedelta(days=7)
    else:
        next_num = 1
        next_mon = week1_monday
    if next_num <= 53:
        _, _, next_month_lbl = default_month_for_monday(next_mon)
        if st.sidebar.button(
            f"⏭️ Sang Tuần {next_num} ({next_mon.strftime('%d/%m/%Y')})",
            width="stretch",
            help=f"Tạo nhanh và mở ngay Tuần {next_num} (từ {next_mon.strftime('%d/%m/%Y')} — {next_month_lbl}).",
        ):
            created = db.upsert_week(next_num, next_mon)
            st.session_state["pending_select_week"] = created.week_number
            st.session_state["sidebar_save_msg"] = (
                f"Đã mở {created.week_header} ({created.month_label})."
            )
            st.rerun()

    if "sidebar_save_msg" in st.session_state:
        st.sidebar.success(st.session_state.pop("sidebar_save_msg"))

    # Bản ghi tuần hiện hành (chỉ đọc từ DB nếu đã lưu; không tự ghi tuần rỗng khi đang gõ)
    saved_week = db.get_week(week_num)
    if saved_week is not None and not is_new_mode:
        active_week = saved_week
    else:
        active_week = WeekRecord(
            week_number=week_num,
            monday_date=monday_date.isoformat(),
            month_label=month_label,
            month_year=m_year,
            month_num=m_num,
            updated_at="",
        )

    st.sidebar.divider()

    # ---------------- Kế thừa mảnh nguồn từ tuần gần nhất ----------------
    st.sidebar.subheader("📋 Kế thừa tuần trước")
    prior_week = db.find_latest_prior_week_with_slots(active_week.week_number)
    if prior_week is None:
        st.sidebar.caption("Chưa có tuần trước đó chứa mảnh nguồn để kế thừa.")
    else:
        prior_slots = db.get_source_slots(prior_week.week_number)
        slot_names = ", ".join(s.slot_label for s in prior_slots)
        st.sidebar.caption(
            f"Tuần gần nhất: **Tuần {prior_week.week_number}** ({prior_week.monday_display}) — "
            f"{len(prior_slots)} mảnh: `{slot_names}`."
        )
        overwrite_inh = st.sidebar.checkbox(
            "Ghi đè cả các mảnh đã có ở tuần hiện tại",
            value=False,
            key="chk_overwrite_inherit",
        )
        if st.sidebar.button(
            f"📋 Kế thừa các mảnh nguồn từ Tuần {prior_week.week_number}",
            width="stretch",
        ):
            # Đảm bảo tuần đích đã tồn tại trong DB trước khi kế thừa mảnh nguồn
            db.upsert_week(
                active_week.week_number,
                active_week.monday_dt,
                month_year=active_week.month_year,
                month_num=active_week.month_num,
            )
            copied = db.inherit_slots_from_week(
                target_week_number=active_week.week_number,
                source_week_number=prior_week.week_number,
                overwrite_existing=overwrite_inh,
            )
            st.session_state["pending_select_week"] = active_week.week_number
            if copied:
                _push_cloud_state_quiet(db)
                st.session_state["sidebar_save_msg"] = (
                    f"Đã kế thừa {len(copied)} mảnh nguồn ({', '.join(copied)}) "
                    f"từ Tuần {prior_week.week_number}. Bạn chỉ cần nạp đè các mảnh có thay đổi!"
                )
                st.rerun()
            else:
                st.sidebar.warning(
                    "Không có mảnh mới nào được kế thừa (các nhãn mảnh nguồn đã tồn tại trong tuần này)."
                )

    st.sidebar.divider()

    # ---------------- Đồng bộ kho lưu vết nhiều máy (_TKB_LuuVet) ----------------
    st.sidebar.subheader("☁️ Dữ liệu dùng chung nhiều máy")
    c_pull, c_push = st.sidebar.columns(2)
    if c_pull.button("🔄 Tải về", width="stretch", help="Tải lại toàn bộ tuần & mảnh nguồn mới nhất từ Google Sheets"):
        gas_url, api_secret = _get_effective_gas_config(db)
        with st.spinner("Đang tải dữ liệu chung từ Google Sheets..."):
            try:
                res = pull_state_from_sheets(gas_url, api_secret)
                if res.get("exists") and res.get("rows"):
                    summary = db.import_state_rows(res["rows"])
                    st.session_state["pending_select_week"] = None
                    st.session_state["sidebar_save_msg"] = (
                        f"☁️ Đã tải về {summary['weeks']} tuần, {summary['slots']} mảnh nguồn từ Google Sheets."
                    )
                    st.rerun()
                else:
                    st.sidebar.info("Chưa có dữ liệu lưu vết trên Google Sheets. Hãy bấm '⬆️ Đẩy lên' từ máy đã có dữ liệu.")
            except GASSyncError as exc:
                st.sidebar.error(str(exc))

    if c_push.button("⬆️ Đẩy lên", width="stretch", help="Lưu toàn bộ các tuần & mảnh nguồn hiện tại lên sheet ẩn Google Sheets"):
        gas_url, api_secret = _get_effective_gas_config(db)
        with st.spinner("Đang lưu dữ liệu chung lên Google Sheets..."):
            try:
                rows = db.export_state_rows()
                res = push_state_to_sheets(gas_url, api_secret, rows)
                st.sidebar.success(f"☁️ Đã lưu {res.get('savedRows', len(rows))} bản ghi lên Google Sheets.")
            except GASSyncError as exc:
                st.sidebar.error(str(exc))

    if _get_secret_value("APP_PASSWORD"):
        if st.sidebar.button("🚪 Đăng xuất", width="stretch"):
            st.session_state["authenticated"] = False
            st.rerun()

    st.sidebar.divider()

    # ---------------- Cài đặt hệ thống ----------------
    with st.sidebar.expander("⚙️ Cài đặt Sinh hoạt & Google Sheets", expanded=False):
        new_w1_mon = st.date_input(
            "Mốc thứ Hai của Tuần 1 năm học",
            value=week1_monday,
            min_value=dt.date(2020, 1, 1),
            max_value=dt.date(2035, 12, 31),
            format="DD/MM/YYYY",
            help="Dùng để tự động nối tiếp Tuần 1, Tuần 2, Tuần 3... mỗi tuần +7 ngày.",
        )
        if st.button("Lưu mốc Tuần 1", width="stretch"):
            db.set_setting("week1_monday", new_w1_mon.isoformat())
            _push_cloud_state_quiet(db)
            st.success(f"Đã lưu mốc Tuần 1: {new_w1_mon.strftime('%d/%m/%Y')}")
            st.rerun()

        st.markdown("---")
        cur_sh = ", ".join(db.get_sh_keywords())
        new_sh = st.text_input(
            "Từ khóa / ký hiệu tiết Sinh hoạt bị trừ",
            value=cur_sh,
            help="Phân tách nhiều từ khóa bằng dấu phẩy. Mặc định đã xác nhận: Sinh hoạt, SH",
        )
        if st.button("Lưu từ khóa Sinh hoạt", width="stretch"):
            saved_kw = db.set_sh_keywords(new_sh)
            _push_cloud_state_quiet(db)
            st.success(f"Đã lưu từ khóa trừ SH: {', '.join(saved_kw)}")
            st.rerun()

        st.markdown("---")
        cur_url, cur_secret = _get_effective_gas_config(db)
        new_url = st.text_input(
            "URL Google Apps Script Web App (/exec)",
            value=cur_url,
            placeholder="https://script.google.com/macros/s/.../exec",
        )
        new_secret = st.text_input(
            "API_SECRET (trùng với Code.gs)",
            value=cur_secret,
            type="password",
        )
        c_save, c_test = st.columns(2)
        if c_save.button("💾 Lưu GAS", width="stretch"):
            db.set_setting("gas_url", new_url.strip())
            db.set_setting("api_secret", new_secret.strip())
            st.success("Đã lưu cấu hình kết nối Google Sheets.")
        if c_test.button("🔌 Thử kết nối", width="stretch"):
            with st.spinner("Đang kiểm tra kết nối Google Apps Script..."):
                try:
                    res = check_gas_connection(new_url.strip(), new_secret.strip())
                    st.success(
                        f"Kết nối thành công tới Google Trang tính: **{res.get('spreadsheetName', 'OK')}**"
                    )
                except GASSyncError as exc:
                    st.error(str(exc))

    return active_week


def _render_upload_tab(db: TKBDatabase, active_week: WeekRecord) -> None:
    st.subheader(f"📂 Nạp file `.TKB` vào {active_week.week_header} ({active_week.month_label})")
    st.caption(
        "Bạn có thể tải lên **1 hoặc nhiều file `.TKB` cùng lúc**, hoặc tải **rải rác nhiều đợt** "
        "(VD: sáng nạp K12-Sáng, chiều nạp thêm K11-Sáng và K10-Chiều). "
        "Mỗi file được gắn một **Nhãn mảnh nguồn** để chống cộng đúp khi nạp lại."
    )

    uploader_key = f"tkb_uploader_{st.session_state.get('uploader_nonce', 0)}"
    uploaded_files = st.file_uploader(
        "Chọn một hoặc nhiều file `.TKB`",
        type=["tkb", "TKB"],
        accept_multiple_files=True,
        key=uploader_key,
    )

    existing_slots = {s.slot_label: s for s in db.get_source_slots(active_week.week_number)}

    if uploaded_files:
        st.markdown("#### Kiểm tra & gán nhãn mảnh nguồn trước khi lưu")
        parsed_batch: list[dict[str, Any]] = []
        first_suggestion: dict[str, Any] | None = None

        for idx, up in enumerate(uploaded_files):
            raw_bytes = up.getvalue()
            meta = suggest_metadata_from_filename(up.name)
            if first_suggestion is None and (meta["week_number"] or meta["monday_date"]):
                first_suggestion = meta

            try:
                parsed: ParsedTKB = parse_tkb_bytes(raw_bytes, filename=up.name)
                parse_err = None
            except TKBParseError as exc:
                parsed = None  # type: ignore[assignment]
                parse_err = str(exc)

            with st.container(border=True):
                col_info, col_slot = st.columns([3, 2])
                with col_info:
                    st.markdown(f"**{idx + 1}. `{up.name}`**")
                    if parse_err:
                        st.error(f"❌ Lỗi đọc file: {parse_err}")
                    else:
                        teacher_cnt = len({s.teacher_name for s in parsed.slots})
                        if parsed.is_empty:
                            st.warning(
                                "⚠️ File `.TKB` hợp lệ nhưng **không có ô tiết nào được xếp (0 tiết)**. "
                                "Kiểm tra xem có chọn nhầm file tổng chưa xếp lịch không."
                            )
                        else:
                            st.success(
                                f"✅ Đọc thành công: **{len(parsed.slots)}** ô tiết | "
                                f"**{teacher_cnt}** GV có lịch | **{len(parsed.classes)}** lớp"
                            )
                        for w in parsed.warnings:
                            if not parsed.is_empty:
                                st.warning(w)
                with col_slot:
                    slot_label = st.text_input(
                        "Nhãn mảnh nguồn (có thể sửa tay)",
                        value=meta["slot_label"],
                        key=f"slot_label_{uploader_key}_{idx}_{up.name}",
                        help="VD: K12-Sáng, K12-Chiều, K11-Sáng, K10-Chiều, Toàn trường",
                    ).strip()
                    if slot_label in existing_slots:
                        old_fn = existing_slots[slot_label].original_filename
                        st.warning(
                            f"⚠️ Mảnh **`{slot_label}`** đã tồn tại trong Tuần {active_week.week_number} "
                            f"(file cũ: `{old_fn}`). Lưu sẽ **THAY THẾ sạch** mảnh này, "
                            "giữ nguyên các mảnh khác (không cộng đúp)."
                        )

                if parse_err is None:
                    parsed_batch.append(
                        {
                            "slot_label": slot_label,
                            "parsed": parsed,
                            "filename": up.name,
                        }
                    )

        # Gợi ý cập nhật số tuần / ngày thứ Hai nếu tên file khớp tuần khác
        if first_suggestion:
            sug_w = first_suggestion["week_number"]
            sug_d = first_suggestion["monday_date"]
            mismatch_w = sug_w is not None and sug_w != active_week.week_number
            mismatch_d = sug_d is not None and sug_d.isoformat() != active_week.monday_date
            if mismatch_w or mismatch_d:
                parts = []
                if sug_w is not None:
                    parts.append(f"Tuần **{sug_w}**")
                if sug_d is not None:
                    _, _, sug_m = default_month_for_monday(sug_d)
                    parts.append(f"thứ Hai **{sug_d.strftime('%d/%m/%Y')}** ({sug_m})")
                st.info(
                    f"💡 Tên file có vẻ thuộc {' — '.join(parts)}, trong khi bạn đang mở "
                    f"**{active_week.week_header}**. "
                    "Nếu muốn chuyển đúng sang tuần gợi ý, bấm nút bên dưới trước khi lưu:"
                )
                if st.button("🔄 Chuyển sang Tuần & Ngày gợi ý từ tên file"):
                    target_w = sug_w if sug_w is not None else active_week.week_number
                    target_d = sug_d if sug_d is not None else active_week.monday_dt
                    saved_w = db.upsert_week(target_w, target_d)
                    st.session_state["pending_select_week"] = saved_w.week_number
                    st.rerun()

        if parsed_batch:
            allow_empty = st.checkbox(
                "Cho phép lưu cả file rỗng (0 tiết)", value=False, key="chk_allow_empty"
            )
            if st.button(
                f"✅ Lưu {len(parsed_batch)} file vào Tuần {active_week.week_number}",
                type="primary",
                width="stretch",
            ):
                labels_in_batch = [item["slot_label"] for item in parsed_batch]
                if any(not lb for lb in labels_in_batch):
                    st.error("Vui lòng nhập Nhãn mảnh nguồn cho tất cả các file trước khi lưu.")
                elif len(labels_in_batch) != len(set(labels_in_batch)):
                    st.error(
                        "Có 2 file trong cùng đợt tải lên bị trùng Nhãn mảnh nguồn! "
                        "Hãy đặt nhãn khác nhau (VD: `K12-Sáng` và `K12-Chiều`) để không ghi đè lẫn nhau."
                    )
                else:
                    # Đảm bảo tuần đã được lưu vào SQLite trước khi lưu mảnh nguồn
                    db.upsert_week(
                        active_week.week_number,
                        active_week.monday_dt,
                        month_year=active_week.month_year,
                        month_num=active_week.month_num,
                    )
                    saved_msgs = []
                    skipped_empty = []
                    for item in parsed_batch:
                        p_obj: ParsedTKB = item["parsed"]
                        if p_obj.is_empty and not allow_empty:
                            skipped_empty.append(item["filename"])
                            continue
                        replaced = db.upsert_source_slot(
                            week_number=active_week.week_number,
                            slot_label=item["slot_label"],
                            parsed_tkb=p_obj,
                            inherited_from_week=None,
                        )
                        action_txt = "Thay thế" if replaced else "Thêm mới"
                        saved_msgs.append(
                            f"{action_txt} `{item['slot_label']}` ← `{item['filename']}` ({len(p_obj.slots)} tiết)"
                        )
                    if saved_msgs:
                        cloud_err = _push_cloud_state_quiet(db)
                        st.session_state["pending_select_week"] = active_week.week_number
                        notice = "\n".join(f"- {m}" for m in saved_msgs)
                        if cloud_err:
                            notice += f"\n- ⚠️ Đã lưu cục bộ nhưng chưa đẩy được lên Cloud: {cloud_err}"
                        st.session_state["last_upload_notice"] = notice
                        st.session_state["uploader_nonce"] = st.session_state.get("uploader_nonce", 0) + 1
                    if skipped_empty:
                        st.warning(
                            f"Đã bỏ qua {len(skipped_empty)} file rỗng 0 tiết: {', '.join(skipped_empty)}"
                        )
                    if saved_msgs:
                        st.rerun()

    if "last_upload_notice" in st.session_state:
        st.success("Đã cập nhật mảnh nguồn thành công:\n" + st.session_state.pop("last_upload_notice"))

    st.divider()

    # ---------------- Danh sách mảnh nguồn hiện có của tuần ----------------
    st.markdown(f"#### 🧩 Các mảnh nguồn đang áp dụng cho {active_week.week_header}")
    current_slots = db.get_source_slots(active_week.week_number)
    if not current_slots:
        st.info(
            "Tuần này chưa có mảnh nguồn `.TKB` nào. Hãy tải file `.TKB` ở phía trên "
            "hoặc bấm **Kế thừa từ tuần trước** ở thanh bên trái."
        )
        return

    for slot in current_slots:
        with st.container(border=True):
            c1, c2, c3, c4 = st.columns([2, 4, 2, 1])
            c1.markdown(f"**`{slot.slot_label}`**")
            if slot.inherited_from_week:
                c1.caption(f"Kế thừa từ Tuần {slot.inherited_from_week}")
            else:
                c1.caption("Tải lên trực tiếp")
            c2.markdown(f"📄 `{slot.original_filename}`")
            c2.caption(f"Nạp lúc: {slot.uploaded_at}")
            c3.metric("Ô tiết TKB", slot.total_slots)
            if c4.button(
                "🗑️ Xóa",
                key=f"del_slot_{active_week.week_number}_{slot.slot_label}",
                help=f"Xóa riêng mảnh nguồn {slot.slot_label} khỏi Tuần {active_week.week_number}",
            ):
                db.delete_source_slot(active_week.week_number, slot.slot_label)
                _push_cloud_state_quiet(db)
                st.rerun()


def _get_all_teacher_choices(db: TKBDatabase, week_number: int) -> list[str]:
    """Lấy danh sách toàn bộ giáo viên theo thứ tự TKB để chọn trong dropdown Dạy thay."""
    names: list[str] = []
    seen: set[str] = set()
    for c in db.get_teacher_catalog():
        tn = c["teacher_name"]
        if tn not in seen:
            seen.add(tn)
            names.append(tn)
    for sr in db.get_source_slots(week_number):
        for s in sr.slots:
            if s.teacher_name not in seen:
                seen.add(s.teacher_name)
                names.append(s.teacher_name)
    return names


def _render_adjustments_tab(db: TKBDatabase, active_week: WeekRecord) -> None:
    st.subheader(f"🔄 Dạy thay & Điều chỉnh giờ — {active_week.week_header}")
    st.caption(
        "Các phiếu dạy thay / điều chỉnh được lưu độc lập với file `.TKB` gốc "
        "(nạp đè lại file `.TKB` trong tuần không làm mất phiếu dạy thay), "
        "tự động cộng/trừ vào tổng tiết tuần, ghi rõ trong Ghi chú ô (`setNote`) và sheet `Theo dõi dạy thay`."
    )

    if "last_adj_notice" in st.session_state:
        st.success(st.session_state.pop("last_adj_notice"))

    teacher_choices = _get_all_teacher_choices(db, active_week.week_number)
    if not teacher_choices:
        st.info(
            "Chưa có danh mục giáo viên. Vui lòng nạp ít nhất 1 file `.TKB` ở tab "
            "**📂 Nạp file .TKB & Mảnh nguồn** trước."
        )
        return

    mode = st.radio(
        "Chọn cách nhập thông tin dạy thay / điều chỉnh",
        options=["✍️ Nhập trực tiếp trên web", "📄 Tải file Word phân công dạy thay (.docx)"],
        horizontal=True,
        key=f"adj_input_mode_{active_week.week_number}",
    )

    if mode == "✍️ Nhập trực tiếp trên web":
        with st.container(border=True):
            adj_type = st.radio(
                "Loại điều chỉnh",
                options=["substitute", "deduct_only", "add_only"],
                format_func=lambda k: {
                    "substitute": "🔄 Dạy thay (-GV nghỉ / +GV dạy thay)",
                    "deduct_only": "➖ Chỉ trừ giờ (GV nghỉ không có người dạy thay / Lớp nghỉ)",
                    "add_only": "➕ Chỉ cộng giờ (Dạy bù / Dạy tăng tiết ngoài TKB)",
                }[k],
                horizontal=True,
                key=f"adj_type_radio_{active_week.week_number}",
            )

            if adj_type in ("substitute", "deduct_only"):
                col_abs, col_sub = st.columns(2)
                absent_t = col_abs.selectbox(
                    "Giáo viên nghỉ / bị trừ giờ",
                    options=teacher_choices,
                    index=None,
                    placeholder="Gõ tên để tìm giáo viên nghỉ...",
                    key=f"adj_absent_{active_week.week_number}",
                )
                sub_t: str | None = None
                if adj_type == "substitute":
                    sub_t = col_sub.selectbox(
                        "Giáo viên dạy thay (được cộng giờ)",
                        options=teacher_choices,
                        index=None,
                        placeholder="Gõ tên để tìm giáo viên dạy thay...",
                        key=f"adj_sub_{active_week.week_number}",
                    )
                else:
                    col_sub.info("Chế độ **Chỉ trừ giờ**: chỉ trừ tiết của giáo viên nghỉ, không cộng cho ai.")

                # Lấy lịch TKB (đã loại trừ tiết Sinh hoạt) của giáo viên nghỉ trong tuần này
                absent_slots = (
                    db.get_teacher_week_slots(active_week.week_number, absent_t, exclude_sh=True)
                    if absent_t
                    else []
                )

                pick_options = ["Chọn trực tiếp từ lịch TKB tuần này (đã lọc bỏ tiết SH)", "Nhập nhanh theo số tiết"]
                default_pick_idx = 0 if absent_slots else 1
                pick_mode = st.radio(
                    "Cách chọn tiết cần điều chỉnh",
                    options=pick_options,
                    index=default_pick_idx,
                    horizontal=True,
                    key=f"adj_pick_mode_{active_week.week_number}_{absent_t}",
                )

                if pick_mode == pick_options[0]:
                    if not absent_t:
                        st.caption("👆 Chọn **Giáo viên nghỉ** phía trên để xem ngay lịch dạy của thầy/cô trong tuần.")
                    elif not absent_slots:
                        st.warning(
                            f"**{absent_t}** hiện không có tiết thực dạy nào (ngoài Sinh hoạt) trong TKB {active_week.week_header}. "
                            "Bạn có thể chuyển sang mục **Nhập nhanh theo số tiết** nếu cần."
                        )
                    else:
                        days_present = sorted({s["day"] for s in absent_slots})
                        day_filter = st.selectbox(
                            "Lọc nhanh theo Thứ (tùy chọn)",
                            options=[None] + days_present,
                            format_func=lambda d: "Tất cả các thứ trong tuần" if d is None else f"Thứ {d}",
                            key=f"adj_day_filter_{active_week.week_number}_{absent_t}",
                        )
                        visible_slots = [
                            s for s in absent_slots if day_filter is None or s["day"] == day_filter
                        ]
                        slot_labels = [
                            f"{(s['session'] + ' ') if s['session'] else ''}T{s['day']}-t{s['period']} | Lớp {s['class_name']} — {s['subject_name']}"
                            for s in visible_slots
                        ]
                        selected_indices = st.multiselect(
                            "Tích chọn các tiết được dạy thay / nghỉ (có thể chọn nhiều tiết cùng lúc)",
                            options=list(range(len(visible_slots))),
                            format_func=lambda i: slot_labels[i],
                            key=f"adj_slot_multi_{active_week.week_number}_{absent_t}_{day_filter}",
                        )

                        # Tự động kiểm tra trùng giờ của GV dạy thay
                        if adj_type == "substitute" and sub_t and selected_indices:
                            all_conflicts: list[str] = []
                            for i in selected_indices:
                                sl = visible_slots[i]
                                all_conflicts.extend(
                                    db.check_substitute_conflict(
                                        active_week.week_number,
                                        sub_t,
                                        sl["day"],
                                        sl["period"],
                                        sl["session"],
                                    )
                                )
                            if all_conflicts:
                                st.warning(
                                    "⚠️ **Cảnh báo trùng giờ của giáo viên dạy thay:**\n"
                                    + "\n".join(f"- {c}" for c in all_conflicts)
                                )

                        reason_txt = st.text_input(
                            "Lý do / Ghi chú (tùy chọn)",
                            placeholder="VD: Đi hỗ trợ GVDG, nghỉ ốm, đi công tác...",
                            key=f"adj_reason_pick_{active_week.week_number}",
                        )

                        if st.button(
                            f"✅ Lưu {len(selected_indices)} tiết điều chỉnh vào Tuần {active_week.week_number}",
                            type="primary",
                            disabled=(len(selected_indices) == 0),
                            key=f"btn_save_adj_pick_{active_week.week_number}",
                        ):
                            try:
                                db.upsert_week(
                                    active_week.week_number,
                                    active_week.monday_dt,
                                    month_year=active_week.month_year,
                                    month_num=active_week.month_num,
                                )
                                for i in selected_indices:
                                    sl = visible_slots[i]
                                    db.add_adjustment(
                                        week_number=active_week.week_number,
                                        adj_type=adj_type,
                                        absent_teacher=absent_t or "",
                                        sub_teacher=sub_t or "",
                                        periods_count=1,
                                        day=sl["day"],
                                        period=sl["period"],
                                        session=sl["session"],
                                        class_name=sl["class_name"],
                                        subject_name=sl["subject_name"],
                                        reason=reason_txt,
                                        source_note="Nhập tay (chọn từ TKB)",
                                    )
                                _push_cloud_state_quiet(db)
                                st.session_state["pending_select_week"] = active_week.week_number
                                st.session_state["last_adj_notice"] = (
                                    f"Đã lưu {len(selected_indices)} tiết điều chỉnh vào {active_week.week_header}."
                                )
                                st.rerun()
                            except ValueError as exc:
                                st.error(str(exc))
                else:
                    # Nhập nhanh theo số tiết
                    c1, c2, c3, c4, c5 = st.columns([1.2, 1.2, 1.2, 1.2, 1.2])
                    day_val = c1.selectbox(
                        "Thứ",
                        options=[None, 2, 3, 4, 5, 6, 7],
                        format_func=lambda d: "(Không rõ)" if d is None else f"Thứ {d}",
                        key=f"adj_man_day_{active_week.week_number}",
                    )
                    sess_val = c2.selectbox(
                        "Buổi",
                        options=["", "Sáng", "Chiều"],
                        format_func=lambda s: "(Không rõ)" if not s else s,
                        key=f"adj_man_sess_{active_week.week_number}",
                    )
                    period_val = c3.selectbox(
                        "Tiết (nếu 1 tiết)",
                        options=[None, 1, 2, 3, 4, 5],
                        format_func=lambda p: "(Nhiều / Không rõ)" if p is None else f"Tiết {p}",
                        key=f"adj_man_per_{active_week.week_number}",
                    )
                    cls_val = c4.text_input("Lớp (tùy chọn)", placeholder="VD: 12A1", key=f"adj_man_cls_{active_week.week_number}")
                    cnt_val = int(
                        c5.number_input("Số tiết", min_value=1, max_value=20, value=1, step=1, key=f"adj_man_cnt_{active_week.week_number}")
                    )
                    c_subj, c_rs = st.columns([1, 2])
                    subj_val = c_subj.text_input("Môn (tùy chọn)", placeholder="VD: Toán", key=f"adj_man_subj_{active_week.week_number}")
                    reason_val = c_rs.text_input("Lý do / Ghi chú", placeholder="VD: Giáo viên bận công tác", key=f"adj_man_rs_{active_week.week_number}")

                    if adj_type == "substitute" and sub_t and day_val and period_val:
                        conflicts = db.check_substitute_conflict(
                            active_week.week_number, sub_t, day_val, period_val, sess_val
                        )
                        if conflicts:
                            st.warning("⚠️ **Cảnh báo trùng giờ:**\n" + "\n".join(f"- {c}" for c in conflicts))

                    if st.button("✅ Lưu phiếu điều chỉnh", type="primary", key=f"btn_save_adj_man_{active_week.week_number}"):
                        try:
                            db.upsert_week(
                                active_week.week_number,
                                active_week.monday_dt,
                                month_year=active_week.month_year,
                                month_num=active_week.month_num,
                            )
                            db.add_adjustment(
                                week_number=active_week.week_number,
                                adj_type=adj_type,
                                absent_teacher=absent_t or "",
                                sub_teacher=sub_t or "",
                                periods_count=cnt_val,
                                day=day_val,
                                period=period_val,
                                session=sess_val,
                                class_name=cls_val,
                                subject_name=subj_val,
                                reason=reason_val,
                                source_note="Nhập tay",
                            )
                            _push_cloud_state_quiet(db)
                            st.session_state["pending_select_week"] = active_week.week_number
                            st.session_state["last_adj_notice"] = (
                                f"Đã lưu phiếu {ADJ_TYPE_LABELS[adj_type]} ({cnt_val} tiết) vào {active_week.week_header}."
                            )
                            st.rerun()
                        except ValueError as exc:
                            st.error(str(exc))
            else:
                # Chỉ cộng giờ (add_only: dạy bù / tăng tiết)
                add_t = st.selectbox(
                    "Giáo viên được cộng giờ (dạy bù / tăng tiết)",
                    options=teacher_choices,
                    index=None,
                    placeholder="Gõ tên để tìm giáo viên...",
                    key=f"adj_add_teacher_{active_week.week_number}",
                )
                c1, c2, c3, c4, c5 = st.columns([1.2, 1.2, 1.2, 1.2, 1.2])
                day_val = c1.selectbox(
                    "Thứ",
                    options=[None, 2, 3, 4, 5, 6, 7],
                    format_func=lambda d: "(Không rõ)" if d is None else f"Thứ {d}",
                    key=f"adj_add_day_{active_week.week_number}",
                )
                sess_val = c2.selectbox(
                    "Buổi",
                    options=["", "Sáng", "Chiều"],
                    format_func=lambda s: "(Không rõ)" if not s else s,
                    key=f"adj_add_sess_{active_week.week_number}",
                )
                period_val = c3.selectbox(
                    "Tiết (nếu 1 tiết)",
                    options=[None, 1, 2, 3, 4, 5],
                    format_func=lambda p: "(Nhiều / Không rõ)" if p is None else f"Tiết {p}",
                    key=f"adj_add_per_{active_week.week_number}",
                )
                cls_val = c4.text_input("Lớp (tùy chọn)", placeholder="VD: 12A1", key=f"adj_add_cls_{active_week.week_number}")
                cnt_val = int(
                    c5.number_input("Số tiết cộng", min_value=1, max_value=20, value=1, step=1, key=f"adj_add_cnt_{active_week.week_number}")
                )
                c_subj, c_rs = st.columns([1, 2])
                subj_val = c_subj.text_input("Môn (tùy chọn)", placeholder="VD: Toán", key=f"adj_add_subj_{active_week.week_number}")
                reason_val = c_rs.text_input("Lý do / Ghi chú", placeholder="VD: Dạy bù tiết nghỉ tuần trước", key=f"adj_add_rs_{active_week.week_number}")

                if add_t and day_val and period_val:
                    conflicts = db.check_substitute_conflict(
                        active_week.week_number, add_t, day_val, period_val, sess_val
                    )
                    if conflicts:
                        st.warning("⚠️ **Cảnh báo trùng giờ:**\n" + "\n".join(f"- {c}" for c in conflicts))

                if st.button("✅ Lưu phiếu cộng giờ", type="primary", key=f"btn_save_adj_add_{active_week.week_number}"):
                    try:
                        db.upsert_week(
                            active_week.week_number,
                            active_week.monday_dt,
                            month_year=active_week.month_year,
                            month_num=active_week.month_num,
                        )
                        db.add_adjustment(
                            week_number=active_week.week_number,
                            adj_type="add_only",
                            sub_teacher=add_t or "",
                            periods_count=cnt_val,
                            day=day_val,
                            period=period_val,
                            session=sess_val,
                            class_name=cls_val,
                            subject_name=subj_val,
                            reason=reason_val,
                            source_note="Nhập tay",
                        )
                        _push_cloud_state_quiet(db)
                        st.session_state["pending_select_week"] = active_week.week_number
                        st.session_state["last_adj_notice"] = (
                            f"Đã lưu phiếu cộng {cnt_val} tiết cho {add_t} vào {active_week.week_header}."
                        )
                        st.rerun()
                    except ValueError as exc:
                        st.error(str(exc))

    else:
        # Chế độ tải file Word PHAN CONG DAY THAY.docx
        docx_nonce = st.session_state.get("docx_uploader_nonce", 0)
        up_docx = st.file_uploader(
            "Chọn file Word phân công dạy thay (.docx)",
            type=["docx"],
            key=f"docx_sub_uploader_{active_week.week_number}_{docx_nonce}",
        )
        if up_docx is not None:
            try:
                parsed_rows = parse_substitution_docx_bytes(
                    up_docx.getvalue(),
                    catalog_names=teacher_choices,
                    filename=up_docx.name,
                )
            except DocxSubParseError as exc:
                st.error(f"❌ Lỗi đọc file Word: {exc}")
                parsed_rows = []

            if up_docx is not None and not parsed_rows:
                st.warning("Không tìm thấy dòng phân công dạy thay nào có dữ liệu trong file Word này.")
            elif parsed_rows:
                st.success(
                    f"✅ Đọc được **{len(parsed_rows)} dòng** phân công dạy thay từ `{up_docx.name}`. "
                    "Vui lòng kiểm tra khớp tên giáo viên (đặc biệt các dòng viết tắt `Thị` / `T.`) rồi bấm Lưu:"
                )
                confirmed_items: list[dict[str, Any]] = []
                for idx, pr in enumerate(parsed_rows):
                    with st.container(border=True):
                        c_chk, c_meta, c_abs, c_sub = st.columns([0.5, 2.2, 2.5, 2.5])
                        keep = c_chk.checkbox(
                            "Chọn",
                            value=True,
                            key=f"docx_keep_{docx_nonce}_{idx}",
                            label_visibility="collapsed",
                        )
                        time_lbl = " ".join(
                            b
                            for b in (
                                pr.session,
                                f"T{pr.day}-t{pr.period}" if pr.day and pr.period else (f"T{pr.day}" if pr.day else (f"Tiết {pr.period}" if pr.period else "")),
                            )
                            if b
                        )
                        c_meta.markdown(f"**#{idx + 1}** `{time_lbl or 'Chưa rõ giờ'}`")
                        c_meta.caption(f"Lớp **{pr.class_name or '?'}** — {pr.subject_name or '?'}")
                        if pr.note_raw:
                            c_meta.caption(f"📝 {pr.note_raw}")

                        abs_idx = teacher_choices.index(pr.absent_match) if pr.absent_match in teacher_choices else None
                        chosen_abs = c_abs.selectbox(
                            f"GV nghỉ (Word: {pr.absent_teacher_raw or 'trống'})",
                            options=teacher_choices,
                            index=abs_idx,
                            placeholder="Chọn đúng GV nghỉ trong TKB...",
                            key=f"docx_abs_{docx_nonce}_{idx}",
                        )
                        if pr.absent_match_status == "normalized":
                            c_abs.caption(f"ℹ️ Gợi ý khớp từ `{pr.absent_teacher_raw}`")
                        elif pr.absent_match_status in ("ambiguous", "unmatched"):
                            c_abs.warning(f"⚠️ Cần chọn tay (Word ghi: `{pr.absent_teacher_raw}`)")

                        sub_idx = teacher_choices.index(pr.sub_match) if pr.sub_match in teacher_choices else None
                        chosen_sub = c_sub.selectbox(
                            f"GV dạy thay (Word: {pr.sub_teacher_raw})",
                            options=teacher_choices,
                            index=sub_idx,
                            placeholder="Chọn đúng GV dạy thay trong TKB...",
                            key=f"docx_sub_{docx_nonce}_{idx}",
                        )
                        if pr.sub_match_status == "normalized":
                            c_sub.caption(f"ℹ️ Gợi ý khớp từ `{pr.sub_teacher_raw}`")
                        elif pr.sub_match_status in ("ambiguous", "unmatched"):
                            c_sub.warning(f"⚠️ Cần chọn tay (Word ghi: `{pr.sub_teacher_raw}`)")

                        if keep and chosen_sub and pr.day and pr.period:
                            confs = db.check_substitute_conflict(
                                active_week.week_number, chosen_sub, pr.day, pr.period, pr.session
                            )
                            if confs:
                                st.warning("⚠️ " + " | ".join(confs))

                        if keep:
                            confirmed_items.append(
                                {
                                    "pr": pr,
                                    "absent": chosen_abs,
                                    "sub": chosen_sub,
                                }
                            )

                if st.button(
                    f"✅ Lưu {len(confirmed_items)} dòng dạy thay từ `{up_docx.name}` vào Tuần {active_week.week_number}",
                    type="primary",
                    width="stretch",
                    disabled=(len(confirmed_items) == 0),
                ):
                    invalid = [
                        i + 1
                        for i, it in enumerate(confirmed_items)
                        if not it["absent"] or not it["sub"] or it["absent"] == it["sub"]
                    ]
                    if invalid:
                        st.error(
                            f"Các dòng {invalid} chưa chọn đủ GV nghỉ & GV dạy thay hợp lệ (hoặc 2 GV đang trùng nhau). "
                            "Vui lòng kiểm tra lại trước khi lưu."
                        )
                    else:
                        db.upsert_week(
                            active_week.week_number,
                            active_week.monday_dt,
                            month_year=active_week.month_year,
                            month_num=active_week.month_num,
                        )
                        for it in confirmed_items:
                            pr = it["pr"]
                            db.add_adjustment(
                                week_number=active_week.week_number,
                                adj_type="substitute",
                                absent_teacher=it["absent"],
                                sub_teacher=it["sub"],
                                periods_count=pr.periods_count,
                                day=pr.day,
                                period=pr.period,
                                session=pr.session,
                                class_name=pr.class_name,
                                subject_name=pr.subject_name,
                                reason=pr.note_raw,
                                source_note=up_docx.name,
                            )
                        _push_cloud_state_quiet(db)
                        st.session_state["pending_select_week"] = active_week.week_number
                        st.session_state["docx_uploader_nonce"] = docx_nonce + 1
                        st.session_state["last_adj_notice"] = (
                            f"Đã lưu {len(confirmed_items)} dòng dạy thay từ `{up_docx.name}` vào {active_week.week_header}."
                        )
                        st.rerun()

    st.divider()

    # ---------------- Danh sách các phiếu điều chỉnh đã lưu của tuần ----------------
    st.markdown(f"#### 📋 Các phiếu Dạy thay / Điều chỉnh đang áp dụng cho {active_week.week_header}")
    saved_adjs = db.get_adjustments(active_week.week_number)
    if not saved_adjs:
        st.info("Tuần này chưa có phiếu dạy thay hoặc điều chỉnh giờ nào.")
        return

    for adj in saved_adjs:
        with st.container(border=True):
            c1, c2, c3, c4 = st.columns([2, 3.8, 1.2, 1])
            c1.markdown(f"**{adj.type_label}**")
            c1.caption(adj.context_tag or "(Nhập theo số tiết)")
            if adj.adj_type == "substitute":
                c2.markdown(f"➖ `{adj.absent_teacher}`  ➜  ➕ **`{adj.sub_teacher}`**")
            elif adj.adj_type == "deduct_only":
                c2.markdown(f"➖ Trừ giờ: **`{adj.absent_teacher}`**")
            else:
                c2.markdown(f"➕ Cộng giờ: **`{adj.sub_teacher}`**")
            extra_info = " | ".join(b for b in (adj.reason, f"Nguồn: {adj.source_note}") if b)
            c2.caption(extra_info)
            c3.metric("Số tiết", adj.periods_count)
            if c4.button("🗑️ Xóa", key=f"del_adj_{adj.id}"):
                db.delete_adjustment(adj.id)
                _push_cloud_state_quiet(db)
                st.rerun()


def _render_preview_and_sync_tab(db: TKBDatabase, active_week: WeekRecord) -> None:
    if db.get_week(active_week.week_number) is None:
        st.subheader(f"📊 Tổng hợp giờ dạy & Đối chiếu nguồn — {active_week.week_header}")
        st.info(
            "Tuần này chưa có dữ liệu. Hãy bấm **💾 Lưu / Mở tuần này** ở thanh bên trái "
            "hoặc nạp ít nhất 1 file `.TKB` ở tab **📂 Nạp file .TKB & Mảnh nguồn**."
        )
        return

    agg = db.aggregate_week(active_week.week_number)
    week = agg["week"]
    teachers = agg["teachers"]
    totals = agg["summary_totals"]

    st.subheader(f"📊 Tổng hợp giờ dạy & Đối chiếu nguồn — {week.week_header}")
    st.caption(
        f"Sheet tháng đích: **{week.month_label}** | "
        f"Từ khóa trừ tiết Sinh hoạt: `{', '.join(agg['sh_keywords'])}`"
    )

    if not agg["source_slots"]:
        st.info("Tuần này chưa có dữ liệu. Vui lòng nạp ít nhất 1 file `.TKB` ở tab **Nạp file `.TKB` & Mảnh nguồn**.")
        return

    # KPI metrics
    m1, m2, m3, m4, m5, m6 = st.columns(6)
    m1.metric("Mảnh nguồn", totals["source_count"])
    active_cnt = totals.get(
        "active_teacher_count", sum(1 for r in teachers if r.get("total_tkb", 0) > 0)
    )
    m2.metric("GV có lịch / Tổng", f"{active_cnt} / {totals['teacher_count']}")
    m3.metric("Tổng tiết TKB", totals["total_tkb"])
    m4.metric("Tiết SH bị trừ", totals["total_sh"])
    m5.metric("Phiếu dạy thay", totals.get("adjustment_count", 0))
    m6.metric("Tổng thực dạy", totals["total_actual"])

    # Cảnh báo tham khảo tên gần giống (KHÔNG tự gộp)
    similar = agg["similar_name_warnings"]
    if similar:
        with st.expander(
            f"⚠️ Cảnh báo tham khảo: phát hiện {len(similar)} cặp tên giáo viên chỉ khác 1–2 ký tự (KHÔNG tự gộp)",
            expanded=False,
        ):
            st.caption(
                "Hệ thống **tuyệt đối không tự động gộp** các tên gần giống nhau vì trường phân biệt "
                "giáo viên trùng tên bằng cách viết khác nhau (VD: `Nguyễn T. Vân Anh` và `Nguyễn Thị Vân Anh`). "
                "Vui lòng chỉ rà soát xem có lỗi gõ nhầm trong file `.TKB` gốc hay không:"
            )
            for a, b, dist in similar:
                st.write(f"- `{a}`  ↔  `{b}` *(khác {dist} ký tự)*")

    # Thanh thao tác Xuất Excel & Đồng bộ Google Sheets
    st.markdown("---")
    col_xl, col_gs = st.columns(2)
    excel_bytes = build_weekly_excel_bytes(agg)
    excel_filename = f"Doi_chieu_Tuan_{week.week_number:02d}_{week.monday_dt.strftime('%d.%m.%Y')}.xlsx"
    with col_xl:
        st.download_button(
            label="📥 Tải file Excel đối chiếu (.xlsx — 2 tab)",
            data=excel_bytes,
            file_name=excel_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
        )
    with col_gs:
        if st.button(
            f"☁️ Đồng bộ {week.week_header} lên Google Trang tính",
            type="primary",
            width="stretch",
        ):
            gas_url, api_secret = _get_effective_gas_config(db)
            with st.spinner("Đang đồng bộ lên Google Trang tính (cập nhật sheet tháng, sheet tổng và chi tiết đối chiếu)..."):
                try:
                    state_rows = db.export_state_rows()
                    resp = sync_week_to_sheets(gas_url, api_secret, agg, state_rows=state_rows)
                    sub_info = (
                        f"\n- Sheet dạy thay: **{resp.get('subSheet', 'Theo dõi dạy thay')}** "
                        f"({resp.get('subRowsWritten', len(agg.get('adjustment_rows', [])))} phiếu tuần này)"
                        if agg.get("adjustment_rows")
                        else ""
                    )
                    st.success(
                        f"✅ Đồng bộ thành công lên Google Trang tính!\n\n"
                        f"- Sheet tháng: **{resp.get('monthSheet', week.month_label)}** "
                        f"(cột `{resp.get('weekHeader', week.week_header)}`, {resp.get('teacherCount', len(teachers))} GV)\n"
                        f"- Sheet tổng hợp: **{resp.get('summarySheet', 'Tổng số giờ giáo viên')}** "
                        f"({resp.get('monthCount', '?')} tháng){sub_info}\n"
                        f"- Sheet đối chiếu: **{resp.get('auditSheet', 'Chi tiết đối chiếu')}** "
                        f"({resp.get('auditRowsWritten', len(agg['detail_rows']))} dòng tuần này)"
                    )
                except GASSyncError as exc:
                    st.error(f"❌ Đồng bộ thất bại:\n\n{exc}")

    st.markdown("---")

    # Bộ lọc xem trước
    f1, f2, f3, f4 = st.columns([3, 3, 2, 2])
    search_q = f1.text_input("🔎 Tìm theo tên giáo viên hoặc môn dạy", value="").strip().casefold()
    all_filenames = ["(Tất cả file TKB nguồn)"] + [s.original_filename for s in agg["source_slots"]]
    filter_file = f2.selectbox("Lọc theo file `.TKB` nguồn", options=all_filenames)
    only_active = f3.checkbox("Chỉ hiện GV có tiết (> 0)", value=False)
    only_sh = f4.checkbox("Chỉ hiện GV có tiết SH", value=False)

    filtered = []
    for t in teachers:
        if search_q and (search_q not in t["teacher_name"].casefold() and search_q not in t["subjects"].casefold()):
            continue
        if filter_file != "(Tất cả file TKB nguồn)":
            if not any(b["original_filename"] == filter_file for b in t["source_breakdown"]):
                continue
        if only_active and t["total_tkb"] == 0:
            continue
        if only_sh and t["sh_deducted"] == 0:
            continue
        filtered.append(t)

    if totals.get("adjustment_count", 0) > 0:
        st.markdown(
            "<div style='display:flex;gap:12px;flex-wrap:wrap;margin:4px 0 8px 0;font-size:13px;'>"
            "<span><b>Chú giải màu dạy thay:</b></span>"
            "<span style='background:#D9EAD3;color:#1E6B35;font-weight:700;padding:2px 8px;border-radius:4px;'>+ Cộng giờ (dạy thay / bù)</span>"
            "<span style='background:#F4CCCC;color:#A61C1C;font-weight:700;padding:2px 8px;border-radius:4px;'>- Trừ giờ (nghỉ / nhờ thay)</span>"
            "<span style='background:#FCE5CD;color:#B45F06;font-weight:700;padding:2px 8px;border-radius:4px;'>± Vừa cộng vừa trừ</span>"
            "</div>",
            unsafe_allow_html=True,
        )

    status_by_row = [t.get("adj_status", "none") for t in filtered]
    df_preview = pd.DataFrame(
        [
            {
                "STT": t["stt"],
                "Họ tên giáo viên": t["teacher_name"],
                "Môn dạy": t["subjects"],
                "Phân bổ theo từng file TKB nguồn & điều chỉnh": t["breakdown_text"].replace("\n", " | "),
                "Tổng tiết TKB": t["total_tkb"],
                "Tiết SH bị trừ": t["sh_deducted"],
                "Điều chỉnh (+/-)": t.get("adj_net", 0),
                "Số tiết thực dạy": t["actual_taught"],
            }
            for t in filtered
        ]
    )

    def _style_preview_row(row: pd.Series) -> list[str]:
        styles = [""] * len(row)
        st_code = status_by_row[int(row.name)] if int(row.name) < len(status_by_row) else "none"
        css = {
            "added": "background-color: #D9EAD3; color: #1E6B35; font-weight: bold;",
            "deducted": "background-color: #F4CCCC; color: #A61C1C; font-weight: bold;",
            "mixed": "background-color: #FCE5CD; color: #B45F06; font-weight: bold;",
        }.get(st_code, "")
        if css and len(styles) >= 8:
            styles[6] = css
            styles[7] = css
        return styles

    styled_df = df_preview.style.apply(_style_preview_row, axis=1) if not df_preview.empty else df_preview
    st.dataframe(
        styled_df,
        width="stretch",
        hide_index=True,
        height=min(520, max(180, len(filtered) * 35 + 45)),
    )

    # Phần mở rộng xem chi tiết lớp/thứ/tiết và ghi chú ô Google Sheets
    with st.expander("🔍 Xem chi tiết lớp / thứ / tiết & Ghi chú ô Google Sheets", expanded=False):
        if filtered:
            teacher_names = [t["teacher_name"] for t in filtered]
            chosen_name = st.selectbox("Chọn giáo viên cần đối chiếu chi tiết", options=teacher_names)
            chosen_t = next(t for t in filtered if t["teacher_name"] == chosen_name)

            df_det = pd.DataFrame(
                [
                    {
                        "Nhãn mảnh nguồn": b["slot_label"],
                        "Tên file TKB nguồn": b["original_filename"],
                        "Số tiết TKB": b["tkb_count"],
                        "Tiết SH trừ": b["sh_count"],
                        "Thực dạy": b["actual_count"],
                        "Chi tiết lớp - thứ/tiết": b["schedule_detail"],
                    }
                    for b in chosen_t["source_breakdown"]
                ]
            )
            st.dataframe(df_det, width="stretch", hide_index=True)

            st.markdown("**Xem trước Ghi chú ô (`setNote`) sẽ gắn lên Google Trang tính cho giáo viên này:**")
            st.code(chosen_t["cell_note"] or "(Không có ghi chú — 0 tiết)", language="text")

        st.markdown("**Xem trước Ghi chú ô tiêu đề cột tuần trên Google Trang tính:**")
        st.code(agg["week_header_note"], language="text")


def _render_overview_tab(db: TKBDatabase) -> None:
    st.subheader("🗓️ Tổng quan các tuần đã lưu cục bộ (SQLite)")
    weeks = db.list_weeks()
    if not weeks:
        st.info("Chưa có tuần nào được lưu trong cơ sở dữ liệu cục bộ.")
        return

    rows = []
    has_adj_flags: list[bool] = []
    weeks_with_adj = 0
    total_adj_records = 0

    for w in weeks:
        agg = db.aggregate_week(w.week_number)
        totals = agg["summary_totals"]
        adjs = agg.get("adjustments", [])
        adj_count = len(adjs)
        adj_periods = sum(a.periods_count for a in adjs)
        if adj_count > 0:
            weeks_with_adj += 1
            total_adj_records += adj_count
            adj_label = f"🔄 Có ({adj_count} phiếu • {adj_periods} tiết)"
            has_adj_flags.append(True)
        else:
            adj_label = "Không"
            has_adj_flags.append(False)

        files_str = "; ".join(f"[{s.slot_label}] {s.original_filename}" for s in agg["source_slots"])
        rows.append(
            {
                "Tuần": f"Tuần {w.week_number}",
                "Ngày thứ Hai": w.monday_display,
                "Sheet tháng": w.month_label,
                "Số mảnh nguồn": totals["source_count"],
                "Dạy thay / Điều chỉnh": adj_label,
                "Số GV": totals["teacher_count"],
                "Tổng tiết TKB": totals["total_tkb"],
                "SH trừ": totals["total_sh"],
                "Thực dạy": totals["total_actual"],
                "Các file .TKB nguồn": files_str or "(Trống)",
            }
        )

    c_m1, c_m2, c_m3 = st.columns(3)
    c_m1.metric("Tổng số tuần đã lưu", len(weeks))
    c_m2.metric("Tuần có dạy thay / điều chỉnh", weeks_with_adj)
    c_m3.metric("Tổng số phiếu dạy thay", total_adj_records)

    df_overview = pd.DataFrame(rows)

    def _style_overview_row(row: pd.Series) -> list[str]:
        has_adj = has_adj_flags[int(row.name)]
        styles = []
        for col in row.index:
            if col == "Dạy thay / Điều chỉnh":
                if has_adj:
                    styles.append("background-color: #FCE5CD; color: #B45F06; font-weight: 700;")
                else:
                    styles.append("color: #777777;")
            else:
                styles.append("")
        return styles

    st.dataframe(
        df_overview.style.apply(_style_overview_row, axis=1),
        width="stretch",
        hide_index=True,
    )

    st.markdown("#### Xóa một tuần khỏi dữ liệu cục bộ")
    c1, c2 = st.columns([3, 1])
    del_week_num = c1.selectbox(
        "Chọn tuần muốn xóa (chỉ xóa trên máy cục bộ, không xóa Google Sheets)",
        options=[w.week_number for w in weeks],
        format_func=lambda n: f"Tuần {n}",
    )
    if c2.button("🗑️ Xóa tuần đã chọn", width="stretch"):
        db.delete_week(int(del_week_num))
        _push_cloud_state_quiet(db)
        if st.session_state.get("sidebar_week_selector") == int(del_week_num):
            st.session_state["pending_select_week"] = None
        st.success(f"Đã xóa Tuần {del_week_num} khỏi dữ liệu quản lý.")
        st.rerun()


def main() -> None:
    if not _require_login_if_configured():
        return

    db = get_db()
    _ensure_cloud_state_loaded(db)

    st.title("🏫 Tổng hợp giờ dạy giáo viên từ file `.TKB`")
    st.caption(
        "Đọc trực tiếp file `.TKB` • Cơ chế Mảnh nguồn chống cộng đúp • Truy vết tên file gốc • Đồng bộ Google Trang tính"
    )
    if "cloud_status_msg" in st.session_state:
        st.toast(st.session_state.pop("cloud_status_msg"))

    active_week = _render_sidebar(db)

    tab1, tab2, tab3, tab4 = st.tabs(
        [
            "📂 Nạp file .TKB & Mảnh nguồn",
            "🔄 Dạy thay & Điều chỉnh giờ",
            "📊 Tổng hợp tuần & Đồng bộ Sheets",
            "🗓️ Tổng quan các tuần đã lưu",
        ]
    )
    with tab1:
        _render_upload_tab(db, active_week)
    with tab2:
        _render_adjustments_tab(db, active_week)
    with tab3:
        _render_preview_and_sync_tab(db, active_week)
    with tab4:
        _render_overview_tab(db)


if __name__ == "__main__":
    main()
