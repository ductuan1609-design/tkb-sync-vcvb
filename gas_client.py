"""Client đồng bộ dữ liệu tuần sang Google Trang tính thông qua Google Apps Script Web App.

Xử lý đầy đủ các lỗi thường gặp với thông báo tiếng Việt rõ ràng:
- Thiếu URL hoặc API_SECRET
- Mất kết nối mạng / hết thời gian chờ
- URL Web App không đúng hoặc chưa cấp quyền truy cập 'Bất kỳ ai (Anyone)'
- Sai mã bí mật API_SECRET
"""

from __future__ import annotations

import requests


class GASSyncError(RuntimeError):
    """Lỗi đồng bộ với Google Apps Script Web App."""


def _validate_credentials(gas_url: str, api_secret: str) -> tuple[str, str]:
    url = (gas_url or "").strip()
    secret = (api_secret or "").strip()
    if not url:
        raise GASSyncError(
            "Chưa cấu hình URL Google Apps Script Web App. "
            "Vui lòng nhập URL (kết thúc bằng /exec) trong mục Cài đặt hoặc file .env."
        )
    if not (url.startswith("https://") or url.startswith("http://")):
        raise GASSyncError(
            "URL Google Apps Script không hợp lệ (phải bắt đầu bằng https://)."
        )
    if "/edit" in url and "/exec" not in url:
        raise GASSyncError(
            "URL bạn nhập là đường dẫn trình soạn thảo (/edit), không phải URL Web App (/exec). "
            "Hãy vào Triển khai (Deploy) -> Quản lý triển khai -> sao chép URL kết thúc bằng /exec."
        )
    if not secret:
        raise GASSyncError(
            "Chưa cấu hình mã bảo mật API_SECRET. "
            "Vui lòng điền API_SECRET trùng khớp với hằng số API_SECRET trong file Code.gs."
        )
    return url, secret


def _post_gas(url: str, payload: dict, timeout: int = 45) -> dict:
    try:
        resp = requests.post(
            url,
            json=payload,
            timeout=timeout,
            allow_redirects=True,
            headers={"Content-Type": "application/json; charset=utf-8"},
        )
    except requests.exceptions.Timeout as exc:
        raise GASSyncError(
            "Quá thời gian chờ phản hồi từ Google Apps Script (timeout). "
            "Vui lòng kiểm tra kết nối Internet và thử lại."
        ) from exc
    except requests.exceptions.ConnectionError as exc:
        raise GASSyncError(
            "Không thể kết nối mạng tới máy chủ Google Apps Script. "
            "Vui lòng kiểm tra kết nối Internet hoặc tường lửa."
        ) from exc
    except requests.exceptions.RequestException as exc:
        raise GASSyncError(f"Lỗi gửi yêu cầu HTTP tới Google Apps Script: {exc}") from exc

    if resp.status_code == 404:
        raise GASSyncError(
            "Không tìm thấy Web App tại URL đã nhập (HTTP 404). "
            "Vui lòng kiểm tra lại đường dẫn triển khai (Deploy URL)."
        )
    if resp.status_code in (401, 403):
        raise GASSyncError(
            f"Google từ chối truy cập (HTTP {resp.status_code}). "
            "Hãy chắc chắn khi Deploy Web App bạn đã chọn mục 'Người có quyền truy cập: Bất kỳ ai (Anyone)'."
        )
    if resp.status_code >= 500:
        raise GASSyncError(
            f"Máy chủ Google Apps Script gặp lỗi nội bộ (HTTP {resp.status_code}). Vui lòng thử lại sau ít giây."
        )

    content_type = resp.headers.get("Content-Type", "")
    text = resp.text or ""
    if "text/html" in content_type.lower() or text.lstrip().startswith("<"):
        raise GASSyncError(
            "Google trả về trang HTML thay vì JSON. Nguyên nhân phổ biến:\n"
            "1. Web App chưa đặt quyền truy cập là 'Bất kỳ ai (Anyone)' (nên bị chuyển hướng tới trang đăng nhập Google).\n"
            "2. Đường dẫn Web App bị sao chép sai (cần URL kết thúc bằng /exec).\n"
            "3. Script bên trong Code.gs gặp lỗi cú pháp chưa lưu/triển khai lại phiên bản mới."
        )

    try:
        data = resp.json()
    except ValueError as exc:
        snippet = text[:200].replace("\n", " ")
        raise GASSyncError(
            f"Phản hồi từ Google Apps Script không phải JSON hợp lệ: {snippet}"
        ) from exc

    if not isinstance(data, dict):
        raise GASSyncError("Phản hồi từ Google Apps Script không đúng định dạng đối tượng JSON.")

    if not data.get("ok"):
        err_code = data.get("code", "")
        err_msg = data.get("error", "Lỗi không xác định từ Apps Script.")
        if err_code == "INVALID_SECRET":
            raise GASSyncError(
                "Sai mã bảo mật API_SECRET! Giá trị API_SECRET trong ứng dụng/.env "
                "không khớp với hằng số API_SECRET trong file Code.gs."
            )
        if err_code == "LOCK_TIMEOUT":
            raise GASSyncError(
                "Google Trang tính đang có một phiên đồng bộ khác chạy đồng thời. "
                "Vui lòng đợi vài giây rồi bấm Đồng bộ lại."
            )
        raise GASSyncError(f"Google Apps Script báo lỗi: {err_msg}")

    return data


def check_gas_connection(gas_url: str, api_secret: str) -> dict:
    """Kiểm tra kết nối và xác thực API_SECRET với Google Apps Script Web App."""
    url, secret = _validate_credentials(gas_url, api_secret)
    return _post_gas(url, {"secret": secret, "action": "ping"}, timeout=20)


def pull_state_from_sheets(gas_url: str, api_secret: str) -> dict:
    """Tải trạng thái các tuần & mảnh nguồn từ sheet ẩn _TKB_LuuVet trên Google Trang tính."""
    url, secret = _validate_credentials(gas_url, api_secret)
    return _post_gas(url, {"secret": secret, "action": "pull_state"}, timeout=35)


def push_state_to_sheets(gas_url: str, api_secret: str, state_rows: list[list]) -> dict:
    """Lưu trạng thái các tuần & mảnh nguồn vào sheet ẩn _TKB_LuuVet trên Google Trang tính."""
    url, secret = _validate_credentials(gas_url, api_secret)
    return _post_gas(
        url,
        {"secret": secret, "action": "push_state", "rows": state_rows},
        timeout=45,
    )


def build_sync_payload(
    aggregated: dict,
    api_secret: str,
    state_rows: list[list] | None = None,
) -> dict:
    """Chuyển đổi kết quả aggregate_week thành JSON payload chuẩn gửi lên Code.gs."""
    week = aggregated["week"]
    teachers_payload = [
        {
            "teacher_name": t["teacher_name"],
            "subjects": t["subjects"],
            "total_tkb": int(t["total_tkb"]),
            "sh_deducted": int(t["sh_deducted"]),
            "actual_taught": int(t["actual_taught"]),
            "adj_status": str(t.get("adj_status", "none")),
            "cell_note": t["cell_note"],
        }
        for t in aggregated["teachers"]
    ]

    detail_payload = [
        {
            "week_label": d["week_label"],
            "monday_date": d["monday_date"],
            "month_label": d["month_label"],
            "teacher_name": d["teacher_name"],
            "subjects": d["subjects"],
            "slot_label": d["slot_label"],
            "original_filename": d["original_filename"],
            "tkb_count": int(d["tkb_count"]),
            "sh_count": int(d["sh_count"]),
            "actual_count": int(d["actual_count"]),
            "schedule_detail": d["schedule_detail"],
        }
        for d in aggregated["detail_rows"]
    ]

    adjustment_payload = [
        {
            "week_label": a["week_label"],
            "monday_date": a["monday_date"],
            "month_label": a["month_label"],
            "type_label": a["type_label"],
            "time_display": a["time_display"],
            "class_name": a["class_name"],
            "subject_name": a["subject_name"],
            "absent_teacher": a["absent_teacher"],
            "sub_teacher": a["sub_teacher"],
            "periods_count": int(a["periods_count"]),
            "reason": a["reason"],
            "source_note": a["source_note"],
        }
        for a in aggregated.get("adjustment_rows", [])
    ]

    payload = {
        "secret": api_secret,
        "action": "sync_week",
        "week": {
            "week_number": int(week.week_number),
            "week_label": f"Tuần {week.week_number}",
            "week_header": week.week_header,
            "monday_date": week.monday_display,
            "monday_iso": week.monday_date,
            "month_label": week.month_label,
            "month_year": int(week.month_year),
            "month_num": int(week.month_num),
            "synced_at": aggregated["synced_at"],
            "header_note": aggregated["week_header_note"],
            "source_files": [
                {
                    "slot_label": s.slot_label,
                    "original_filename": s.original_filename,
                    "total_slots": int(s.total_slots),
                }
                for s in aggregated["source_slots"]
            ],
        },
        "teachers": teachers_payload,
        "detail_rows": detail_payload,
        "adjustment_rows": adjustment_payload,
    }
    if state_rows is not None:
        payload["state_rows"] = state_rows
    return payload


def sync_week_to_sheets(
    gas_url: str,
    api_secret: str,
    aggregated: dict,
    state_rows: list[list] | None = None,
) -> dict:
    """Đồng bộ toàn bộ dữ liệu một tuần lên Google Trang tính đích."""
    url, secret = _validate_credentials(gas_url, api_secret)
    if not aggregated.get("source_slots"):
        raise GASSyncError(
            "Tuần đang chọn chưa có mảnh nguồn .TKB nào. "
            "Vui lòng nạp ít nhất 1 file .TKB trước khi đồng bộ."
        )
    payload = build_sync_payload(aggregated, secret, state_rows=state_rows)
    return _post_gas(url, payload, timeout=60)
