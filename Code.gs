/**
 * Google Apps Script Web App nhận dữ liệu từ ứng dụng Python (Streamlit)
 * để tự động tổng hợp giờ dạy giáo viên năm học trên một Google Trang tính duy nhất.
 *
 * HƯỚNG DẪN CÀI ĐẶT NHANH:
 * 1. Tạo một Google Trang tính mới -> chọn Tiện ích mở rộng -> Apps Script.
 * 2. Xóa toàn bộ mã mẫu và dán toàn bộ nội dung file Code.gs này vào.
 * 3. Đổi hằng số API_SECRET bên dưới thành chuỗi bí mật của bạn (trùng với file .env).
 * 4. Bấm Triển khai (Deploy) -> Tùy chọn triển khai mới (New deployment) -> Ứng dụng web (Web app):
 *      - Thực thi dưới tên: Tôi (Me)
 *      - Người có quyền truy cập: Bất kỳ ai (Anyone)
 * 5. Sao chép URL Web App (kết thúc bằng /exec) dán vào file .env hoặc mục Cài đặt của ứng dụng.
 */

// ============================================================================
// CẤU HÌNH BẢO MẬT (Đổi chuỗi này và điền giống hệt vào API_SECRET trong .env)
// ============================================================================
const API_SECRET = "THAY_BANG_MA_BI_MAT_CUA_BAN";

const SUMMARY_SHEET_NAME = "Tổng số giờ giáo viên";
const SUB_SHEET_NAME = "Theo dõi dạy thay";
const AUDIT_SHEET_NAME = "Chi tiết đối chiếu";
const STATE_SHEET_NAME = "_TKB_LuuVet";
const MONTH_SHEET_REGEX = /^Tháng\s+(\d{1,2})\s+năm\s+(\d{4})$/;
const WEEK_HEADER_REGEX = /^Tuần\s+(\d+)\s*\(từ\s+(\d{1,2})\/(\d{1,2})\/(\d{4})\)$/i;

const COLOR_HEADER_BG = "#1F4E78";
const COLOR_HEADER_FG = "#FFFFFF";
const COLOR_TOTAL_BG = "#D9E1F2";
const COLOR_QUOTA_BG = "#FFF2CC";
const COLOR_DIFF_BG = "#E2EFDA";
const COLOR_ZEBRA_BG = "#F7F9FC";
const COLOR_BORDER = "#BFBFBF";

// Bảng 3 màu đánh dấu dạy thay / điều chỉnh giờ trên các ô tuần của sheet tháng
const COLOR_ADJ_ADD_BG = "#D9EAD3";
const COLOR_ADJ_ADD_FG = "#1E6B35";
const COLOR_ADJ_DEDUCT_BG = "#F4CCCC";
const COLOR_ADJ_DEDUCT_FG = "#A61C1C";
const COLOR_ADJ_MIXED_BG = "#FCE5CD";
const COLOR_ADJ_MIXED_FG = "#B45F06";

// ============================================================================
// HTTP ENTRYPOINTS
// ============================================================================

function doGet() {
  return jsonResponse({
    ok: true,
    service: "TKB Sync Google Apps Script",
    message: "Web App đang hoạt động. Vui lòng gửi POST JSON kèm API_SECRET để đồng bộ.",
  });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  var hasLock = false;
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse({ ok: false, code: "EMPTY_BODY", error: "Không nhận được dữ liệu JSON." });
    }

    var payload;
    try {
      payload = JSON.parse(e.postData.contents);
    } catch (parseErr) {
      return jsonResponse({ ok: false, code: "INVALID_JSON", error: "Dữ liệu gửi lên không phải JSON hợp lệ." });
    }

    if (!payload || payload.secret !== API_SECRET) {
      return jsonResponse({
        ok: false,
        code: "INVALID_SECRET",
        error: "Mã xác thực API_SECRET không chính xác.",
      });
    }

    var action = payload.action || "sync_week";
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    if (action === "ping") {
      return jsonResponse({
        ok: true,
        spreadsheetName: ss.getName(),
        spreadsheetId: ss.getId(),
      });
    }

    if (action === "pull_state") {
      return jsonResponse(handlePullState(ss));
    }

    if (action !== "sync_week" && action !== "push_state") {
      return jsonResponse({ ok: false, code: "UNKNOWN_ACTION", error: "Hành động không hỗ trợ: " + action });
    }

    hasLock = lock.tryLock(30000);
    if (!hasLock) {
      return jsonResponse({
        ok: false,
        code: "LOCK_TIMEOUT",
        error: "Trang tính đang bận đồng bộ từ yêu cầu khác. Vui lòng thử lại sau ít giây.",
      });
    }

    var result;
    if (action === "push_state") {
      result = handlePushState(ss, payload.rows || []);
    } else {
      result = handleSyncWeek(ss, payload);
    }
    SpreadsheetApp.flush();
    return jsonResponse(result);
  } catch (err) {
    return jsonResponse({
      ok: false,
      code: "SERVER_ERROR",
      error: err && err.message ? err.message : String(err),
    });
  } finally {
    if (hasLock) {
      lock.releaseLock();
    }
  }
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON
  );
}

// ============================================================================
// CORE SYNC ORCHESTRATION
// ============================================================================

function handleSyncWeek(ss, payload) {
  var week = payload.week;
  var teachers = payload.teachers || [];
  var detailRows = payload.detail_rows || [];
  var adjustmentRows = payload.adjustment_rows || [];

  if (!week || !week.month_label || !week.week_header) {
    throw new Error("Thiếu thông tin tuần (week.month_label hoặc week.week_header).");
  }

  // 1. Tạo hoặc cập nhật sheet tháng hiện tại (giữ đúng thứ tự danh sách GV trong TKB)
  var monthInfo = syncMonthSheet(ss, week, teachers);

  // 1b. Đồng bộ danh sách & thứ tự GV chuẩn TKB sang tất cả các sheet tháng khác đã có
  alignOtherMonthSheetsToTkbOrder(ss, week.month_label, teachers);

  // 2. Tạo hoặc cập nhật sheet Theo dõi dạy thay (nếu có dữ liệu hoặc sheet đã tồn tại)
  var subRowsWritten = syncSubstitutionSheet(ss, week, adjustmentRows);

  // 2b. Tạo hoặc cập nhật sheet Chi tiết đối chiếu
  var auditRowsWritten = syncAuditSheet(ss, week, detailRows);

  // 3. Tạo hoặc dựng lại sheet Tổng số giờ giáo viên (luôn đặt đầu tiên, đúng thứ tự TKB)
  var canonicalOrder = [];
  for (var i = 0; i < teachers.length; i++) {
    var nm = normalizeName(teachers[i].teacher_name);
    if (nm) canonicalOrder.push(nm);
  }
  var summaryInfo = rebuildSummarySheet(ss, canonicalOrder);

  // 4. Lưu luôn trạng thái mảnh nguồn vào sheet ẩn _TKB_LuuVet nếu payload gửi kèm
  if (payload.state_rows && payload.state_rows.length > 0) {
    handlePushState(ss, payload.state_rows);
  }

  // 5. Sắp xếp lại thứ tự các tab: Tổng -> các Tháng -> Theo dõi dạy thay -> Chi tiết đối chiếu -> _TKB_LuuVet (ẩn)
  reorderSheets(ss);

  // 6. Xóa Sheet1 / Trang tính1 mặc định nếu hoàn toàn trống
  removeDefaultEmptySheetIfUnused(ss);

  return {
    ok: true,
    monthSheet: week.month_label,
    weekHeader: week.week_header,
    teacherCount: monthInfo.teacherCount,
    summarySheet: SUMMARY_SHEET_NAME,
    monthCount: summaryInfo.monthCount,
    subSheet: SUB_SHEET_NAME,
    subRowsWritten: subRowsWritten,
    auditSheet: AUDIT_SHEET_NAME,
    auditRowsWritten: auditRowsWritten,
  };
}

// ============================================================================
// 1. SHEET THÁNG: "Tháng [M] năm [YYYY]"
// ============================================================================

function syncMonthSheet(ss, week, incomingTeachers) {
  var sheetName = String(week.month_label).trim();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }

  var existing = readExistingMonthSheet(sheet);

  // Map giáo viên: name -> { subjects, weekValues: {weekHeader: int}, weekNotes: {weekHeader: str}, quota: any }
  var teacherMap = existing.teachers;
  var weekHeaders = existing.weekHeaders.slice(); // danh sách tiêu đề cột tuần hiện có
  var headerNotes = existing.headerNotes; // weekHeader -> note

  var targetHeader = String(week.week_header).trim();
  var targetWeekNum = Number(week.week_number);

  // Tìm xem tuần này đã có cột chưa (khớp chính xác hoặc cùng số tuần)
  var matchedOldHeader = null;
  for (var i = 0; i < weekHeaders.length; i++) {
    var h = weekHeaders[i];
    if (h === targetHeader || extractWeekNumber(h) === targetWeekNum) {
      matchedOldHeader = h;
      break;
    }
  }

  if (matchedOldHeader !== null && matchedOldHeader !== targetHeader) {
    // Đổi tiêu đề cột tuần nếu ngày thứ Hai của cùng tuần N được điều chỉnh
    for (var idx = 0; idx < weekHeaders.length; idx++) {
      if (weekHeaders[idx] === matchedOldHeader) {
        weekHeaders[idx] = targetHeader;
        break;
      }
    }
    delete headerNotes[matchedOldHeader];
    var existingNames = Object.keys(teacherMap);
    for (var en = 0; en < existingNames.length; en++) {
      var rec = teacherMap[existingNames[en]];
      delete rec.weekValues[matchedOldHeader];
      delete rec.weekNotes[matchedOldHeader];
      delete rec.weekStatuses[matchedOldHeader];
    }
  } else if (matchedOldHeader === null) {
    weekHeaders.push(targetHeader);
  }

  // Sắp xếp các cột tuần tăng dần theo ngày bắt đầu tuần
  weekHeaders.sort(compareWeekHeaders);

  // Cập nhật ghi chú ô tiêu đề cột tuần này
  headerNotes[targetHeader] = week.header_note || "";

  // Đặt lại giá trị, ghi chú và trạng thái màu cũ của riêng cột tuần đang đồng bộ cho mọi GV hiện có
  var allOldNames = Object.keys(teacherMap);
  for (var k = 0; k < allOldNames.length; k++) {
    var oldRec = teacherMap[allOldNames[k]];
    oldRec.weekValues[targetHeader] = 0;
    oldRec.weekNotes[targetHeader] = "";
    oldRec.weekStatuses[targetHeader] = "none";
  }

  // Cập nhật / bổ sung giáo viên từ dữ liệu tuần mới
  for (var t = 0; t < incomingTeachers.length; t++) {
    var item = incomingTeachers[t];
    var name = normalizeName(item.teacher_name);
    if (!name) continue;

    if (!teacherMap[name]) {
      teacherMap[name] = {
        subjects: item.subjects || "",
        weekValues: {},
        weekNotes: {},
        weekStatuses: {},
        quota: "",
      };
    } else {
      teacherMap[name].subjects = mergeSubjects(teacherMap[name].subjects, item.subjects || "");
    }

    var actualVal = Number(item.actual_taught || 0);
    teacherMap[name].weekValues[targetHeader] = actualVal;
    // Giữ nguyên ghi chú ô khi có phát sinh giờ hoặc điều chỉnh dạy thay; trống thì xóa ghi chú
    teacherMap[name].weekNotes[targetHeader] = item.cell_note ? String(item.cell_note) : "";
    teacherMap[name].weekStatuses[targetHeader] = String(item.adj_status || "none");
  }

  // Sắp xếp giáo viên ĐÚNG THEO THỨ TỰ DANH MỤC TKB (VD: 1. Bùi Thị Lan Anh, 2. Bùi Thị Thúy Hà, ...)
  var orderedNames = [];
  var seenOrdered = {};
  for (var oi = 0; oi < incomingTeachers.length; oi++) {
    var inName = normalizeName(incomingTeachers[oi].teacher_name);
    if (inName && teacherMap[inName] && !seenOrdered[inName]) {
      seenOrdered[inName] = true;
      orderedNames.push(inName);
    }
  }
  // Giữ lại các GV từng có trên sheet này nhưng không nằm trong danh sách mới (nếu có)
  var extraNames = [];
  var allMapKeys = Object.keys(teacherMap);
  for (var ek = 0; ek < allMapKeys.length; ek++) {
    if (!seenOrdered[allMapKeys[ek]]) {
      extraNames.push(allMapKeys[ek]);
    }
  }
  extraNames.sort(compareVietnameseStrings);
  var sortedNames = orderedNames.concat(extraNames);
  var numWeeks = weekHeaders.length;
  var totalCols = 3 + numWeeks + 3; // STT, Họ tên, Môn | Tuần... | Tổng tháng, Định mức, Thừa/Thiếu
  var tableRows = sortedNames.length + 1; // Dòng 2 là tiêu đề cột, từ dòng 3 là dữ liệu GV (dòng 1 là chú thích màu cố định)

  // Chuẩn bị mảng giá trị và ghi chú (bắt đầu ghi từ dòng 2)
  var headers = ["STT", "Họ tên giáo viên", "Môn dạy"]
    .concat(weekHeaders)
    .concat(["Tổng tháng", "Định mức tiết/tháng", "Thừa / Thiếu tiết"]);

  var values = [headers];
  var notes = [new Array(totalCols).fill("")];
  var statusGrid = [];
  for (var w = 0; w < numWeeks; w++) {
    notes[0][3 + w] = headerNotes[weekHeaders[w]] || "";
  }

  var sep = getFormulaArgSeparator(ss);
  var firstWeekColLetter = colToLetter(4);
  var lastWeekColLetter = colToLetter(3 + numWeeks);
  var totalColLetter = colToLetter(4 + numWeeks);
  var quotaColLetter = colToLetter(5 + numWeeks);

  for (var r = 0; r < sortedNames.length; r++) {
    var tName = sortedNames[r];
    var tRec = teacherMap[tName];
    var sheetRow = r + 3;

    var rowVals = [r + 1, tName, tRec.subjects || ""];
    var rowNotes = ["", "", ""];
    var rowStatuses = [];

    for (var wi = 0; wi < numWeeks; wi++) {
      var wh = weekHeaders[wi];
      var val = tRec.weekValues.hasOwnProperty(wh) ? Number(tRec.weekValues[wh]) : 0;
      rowVals.push(val);
      rowNotes.push(String(tRec.weekNotes[wh] || ""));
      rowStatuses.push((tRec.weekStatuses && tRec.weekStatuses[wh]) || "none");
    }

    var sumFormula =
      numWeeks > 0
        ? "=SUM(" + firstWeekColLetter + sheetRow + ":" + lastWeekColLetter + sheetRow + ")"
        : 0;
    var quotaVal = tRec.quota !== undefined && tRec.quota !== null ? tRec.quota : "";
    var diffFormula =
      "=IF(" +
      quotaColLetter +
      sheetRow +
      '=""' +
      sep +
      '""' +
      sep +
      totalColLetter +
      sheetRow +
      "-" +
      quotaColLetter +
      sheetRow +
      ")";

    rowVals.push(sumFormula, quotaVal, diffFormula);
    rowNotes.push("", "", "");

    values.push(rowVals);
    notes.push(rowNotes);
    statusGrid.push(rowStatuses);
  }

  // Ghi sạch dữ liệu, ghi chú và định dạng
  sheet.clearContents();
  sheet.clearNotes();
  sheet.clearFormats();

  ensureSheetSize(sheet, tableRows + 1, Math.max(totalCols, 7));
  var fullRange = sheet.getRange(2, 1, tableRows, totalCols);
  fullRange.setValues(values);
  fullRange.setNotes(notes);

  formatSummaryOrMonthSheet(sheet, tableRows, totalCols, numWeeks, statusGrid, true);

  return {
    teacherCount: sortedNames.length,
    totalColIndex: 4 + numWeeks,
  };
}

/**
 * Đảm bảo mọi sheet tháng khác đã tồn tại cũng có đủ 100% giáo viên đúng thứ tự TKB
 * (bảo toàn toàn bộ số tiết các tuần cũ, ghi chú ô và Định mức tiết/tháng nhập tay).
 */
function alignOtherMonthSheetsToTkbOrder(ss, currentMonthName, incomingTeachers) {
  if (!incomingTeachers || incomingTeachers.length === 0) return;
  var months = getSortedMonthSheets(ss);
  var sep = getFormulaArgSeparator(ss);

  for (var m = 0; m < months.length; m++) {
    if (months[m].name === String(currentMonthName).trim()) continue;
    var sheet = months[m].sheet;
    var existing = readExistingMonthSheet(sheet);
    var weekHeaders = existing.weekHeaders.slice().sort(compareWeekHeaders);
    if (weekHeaders.length === 0) continue;

    var teacherMap = existing.teachers;
    var headerNotes = existing.headerNotes;

    // Bổ sung GV 0 tiết còn thiếu & chuẩn hóa thứ tự theo incomingTeachers
    var orderedNames = [];
    var seen = {};
    for (var t = 0; t < incomingTeachers.length; t++) {
      var item = incomingTeachers[t];
      var name = normalizeName(item.teacher_name);
      if (!name || seen[name]) continue;
      seen[name] = true;
      orderedNames.push(name);
      if (!teacherMap[name]) {
        teacherMap[name] = {
          subjects: item.subjects || "",
          weekValues: {},
          weekNotes: {},
          weekStatuses: {},
          quota: "",
        };
      } else {
        teacherMap[name].subjects = mergeSubjects(teacherMap[name].subjects, item.subjects || "");
      }
    }
    var extra = Object.keys(teacherMap)
      .filter(function (k) {
        return !seen[k];
      })
      .sort(compareVietnameseStrings);
    var sortedNames = orderedNames.concat(extra);

    var numWeeks = weekHeaders.length;
    var totalCols = 3 + numWeeks + 3;
    var tableRows = sortedNames.length + 1;
    var headers = ["STT", "Họ tên giáo viên", "Môn dạy"]
      .concat(weekHeaders)
      .concat(["Tổng tháng", "Định mức tiết/tháng", "Thừa / Thiếu tiết"]);

    var values = [headers];
    var notes = [new Array(totalCols).fill("")];
    var statusGrid = [];
    for (var w = 0; w < numWeeks; w++) {
      notes[0][3 + w] = headerNotes[weekHeaders[w]] || "";
    }

    var firstWeekColLetter = colToLetter(4);
    var lastWeekColLetter = colToLetter(3 + numWeeks);
    var totalColLetter = colToLetter(4 + numWeeks);
    var quotaColLetter = colToLetter(5 + numWeeks);

    for (var r = 0; r < sortedNames.length; r++) {
      var tName = sortedNames[r];
      var tRec = teacherMap[tName];
      var sheetRow = r + 3;
      var rowVals = [r + 1, tName, tRec.subjects || ""];
      var rowNotes = ["", "", ""];
      var rowStatuses = [];
      for (var wi = 0; wi < numWeeks; wi++) {
        var wh = weekHeaders[wi];
        var val = tRec.weekValues.hasOwnProperty(wh) ? Number(tRec.weekValues[wh]) : 0;
        rowVals.push(val);
        rowNotes.push(String(tRec.weekNotes[wh] || ""));
        rowStatuses.push((tRec.weekStatuses && tRec.weekStatuses[wh]) || "none");
      }
      var sumFormula =
        "=SUM(" + firstWeekColLetter + sheetRow + ":" + lastWeekColLetter + sheetRow + ")";
      var quotaVal = tRec.quota !== undefined && tRec.quota !== null ? tRec.quota : "";
      var diffFormula =
        "=IF(" +
        quotaColLetter +
        sheetRow +
        '=""' +
        sep +
        '""' +
        sep +
        totalColLetter +
        sheetRow +
        "-" +
        quotaColLetter +
        sheetRow +
        ")";
      rowVals.push(sumFormula, quotaVal, diffFormula);
      rowNotes.push("", "", "");
      values.push(rowVals);
      notes.push(rowNotes);
      statusGrid.push(rowStatuses);
    }

    sheet.clearContents();
    sheet.clearNotes();
    sheet.clearFormats();
    ensureSheetSize(sheet, tableRows + 1, Math.max(totalCols, 7));
    var rng = sheet.getRange(2, 1, tableRows, totalCols);
    rng.setValues(values);
    rng.setNotes(notes);
    formatSummaryOrMonthSheet(sheet, tableRows, totalCols, numWeeks, statusGrid, true);
  }
}

function findMonthHeaderRowIndex(rows2d) {
  if (!rows2d || rows2d.length === 0) return 0;
  var maxScan = Math.min(rows2d.length, 3);
  for (var r = 0; r < maxScan; r++) {
    if (String(rows2d[r][1] || "").trim() === "Họ tên giáo viên") {
      return r;
    }
  }
  return 0;
}

function readExistingMonthSheet(sheet) {
  var result = {
    teachers: {},
    weekHeaders: [],
    headerNotes: {},
  };
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 1 || lastCol < 4) {
    return result;
  }

  var allValues = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  var allNotes = sheet.getRange(1, 1, lastRow, lastCol).getNotes();
  var allBgs = sheet.getRange(1, 1, lastRow, lastCol).getBackgrounds();
  var headerIdx = findMonthHeaderRowIndex(allValues);
  var headerRow = allValues[headerIdx];

  var weekColIndices = [];
  var quotaColIdx = -1;

  for (var c = 0; c < lastCol; c++) {
    var h = String(headerRow[c] || "").trim();
    if (!h) continue;
    if (h === "Định mức tiết/tháng") {
      quotaColIdx = c;
    } else if (c >= 3 && h !== "Tổng tháng" && h !== "Thừa / Thiếu tiết" && WEEK_HEADER_REGEX.test(h)) {
      weekColIndices.push({ colIdx: c, header: h });
      result.weekHeaders.push(h);
      result.headerNotes[h] = String(allNotes[headerIdx][c] || "");
    }
  }

  for (var r = headerIdx + 1; r < lastRow; r++) {
    var name = normalizeName(allValues[r][1]);
    if (!name) continue;
    var subjects = String(allValues[r][2] || "").trim();
    var weekValues = {};
    var weekNotes = {};
    var weekStatuses = {};
    for (var wi = 0; wi < weekColIndices.length; wi++) {
      var info = weekColIndices[wi];
      var rawV = allValues[r][info.colIdx];
      weekValues[info.header] = rawV === "" || rawV === null ? 0 : Number(rawV) || 0;
      weekNotes[info.header] = String(allNotes[r][info.colIdx] || "");
      weekStatuses[info.header] = bgHexToAdjStatus(allBgs[r][info.colIdx]);
    }
    var quotaVal = quotaColIdx >= 0 ? allValues[r][quotaColIdx] : "";
    result.teachers[name] = {
      subjects: subjects,
      weekValues: weekValues,
      weekNotes: weekNotes,
      weekStatuses: weekStatuses,
      quota: quotaVal,
    };
  }

  return result;
}

// ============================================================================
// 2. SHEET TỔNG HỢP: "Tổng số giờ giáo viên" (LUÔN ĐẶT ĐẦU TIÊN)
// ============================================================================

function rebuildSummarySheet(ss, canonicalOrder) {
  var sheet = ss.getSheetByName(SUMMARY_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SUMMARY_SHEET_NAME, 0);
  }

  // Bảo toàn Định mức tiết/năm và danh sách GV đã từng có trên sheet tổng
  var existingSummary = readExistingSummaryQuotas(sheet);

  // Tìm tất cả các sheet tháng và sắp xếp đúng trình tự thời gian
  var monthSheets = getSortedMonthSheets(ss);

  // Gom hợp danh sách giáo viên từ tất cả sheet tháng + sheet tổng hiện tại
  var teacherSubjects = {};
  var monthDerivedOrder = [];
  var seenDerived = {};

  var existingNames = Object.keys(existingSummary.subjects);
  for (var e = 0; e < existingNames.length; e++) {
    teacherSubjects[existingNames[e]] = existingSummary.subjects[existingNames[e]];
  }

  var monthMeta = []; // { name, totalColLetter }
  for (var m = 0; m < monthSheets.length; m++) {
    var mSheet = monthSheets[m].sheet;
    var mName = monthSheets[m].name;
    var lastRow = mSheet.getLastRow();
    var lastCol = mSheet.getLastColumn();
    if (lastRow < 1 || lastCol < 4) continue;

    var scanRows = Math.min(lastRow, 3);
    var topRows = mSheet.getRange(1, 1, scanRows, lastCol).getValues();
    var hIdx = findMonthHeaderRowIndex(topRows);
    var headerRow = topRows[hIdx];
    var dataStartRow = hIdx + 2;
    var totalColIdx = -1;
    for (var c = 0; c < lastCol; c++) {
      if (String(headerRow[c] || "").trim() === "Tổng tháng") {
        totalColIdx = c + 1;
        break;
      }
    }
    if (totalColIdx < 1) continue;

    monthMeta.push({
      name: mName,
      totalColLetter: colToLetter(totalColIdx),
    });

    if (lastRow >= dataStartRow) {
      var rows = mSheet.getRange(dataStartRow, 2, lastRow - dataStartRow + 1, 2).getValues();
      for (var r = 0; r < rows.length; r++) {
        var tName = normalizeName(rows[r][0]);
        if (!tName) continue;
        if (!seenDerived[tName]) {
          seenDerived[tName] = true;
          monthDerivedOrder.push(tName);
        }
        var subj = String(rows[r][1] || "").trim();
        teacherSubjects[tName] = mergeSubjects(teacherSubjects[tName] || "", subj);
      }
    }
  }

  // Giữ đúng thứ tự danh mục TKB (canonicalOrder từ lần đồng bộ, fallback theo thứ tự sheet tháng)
  var baseOrder =
    canonicalOrder && canonicalOrder.length > 0 ? canonicalOrder : monthDerivedOrder;
  var sortedNames = [];
  var seenFinal = {};
  for (var b = 0; b < baseOrder.length; b++) {
    var bn = normalizeName(baseOrder[b]);
    if (bn && teacherSubjects.hasOwnProperty(bn) && !seenFinal[bn]) {
      seenFinal[bn] = true;
      sortedNames.push(bn);
    }
  }
  var extraSummary = [];
  var allSumKeys = Object.keys(teacherSubjects);
  for (var sk = 0; sk < allSumKeys.length; sk++) {
    if (!seenFinal[allSumKeys[sk]]) {
      extraSummary.push(allSumKeys[sk]);
    }
  }
  extraSummary.sort(compareVietnameseStrings);
  sortedNames = sortedNames.concat(extraSummary);
  var numMonths = monthMeta.length;
  var totalCols = 3 + numMonths + 3; // STT, Họ tên, Môn | Tháng... | Tổng cả năm, Định mức, Thừa/Thiếu
  var totalRows = sortedNames.length + 1;

  var headers = ["STT", "Họ tên giáo viên", "Môn dạy"];
  for (var mi = 0; mi < numMonths; mi++) {
    headers.push(monthMeta[mi].name);
  }
  headers.push("Tổng cả năm", "Định mức tiết/năm", "Thừa / Thiếu tiết");

  var sep = getFormulaArgSeparator(ss);
  var values = [headers];
  var firstMonthColLetter = colToLetter(4);
  var lastMonthColLetter = colToLetter(3 + numMonths);
  var totalYearColLetter = colToLetter(4 + numMonths);
  var quotaYearColLetter = colToLetter(5 + numMonths);

  for (var idx = 0; idx < sortedNames.length; idx++) {
    var name = sortedNames[idx];
    var sheetRow = idx + 2;
    var rowVals = [idx + 1, name, teacherSubjects[name] || ""];

    // Công thức tra cứu động sang cột Tổng tháng của từng sheet tháng (KHÔNG dán số cứng)
    for (var k = 0; k < numMonths; k++) {
      var safeSheetName = monthMeta[k].name.replace(/'/g, "''");
      var mTotalCol = monthMeta[k].totalColLetter;
      var lookupFormula =
        "=IFERROR(INDEX('" +
        safeSheetName +
        "'!$" +
        mTotalCol +
        ":$" +
        mTotalCol +
        sep +
        "MATCH($B" +
        sheetRow +
        sep +
        "'" +
        safeSheetName +
        "'!$B:$B" +
        sep +
        "0))" +
        sep +
        "0)";
      rowVals.push(lookupFormula);
    }

    var sumYearFormula =
      numMonths > 0
        ? "=SUM(" + firstMonthColLetter + sheetRow + ":" + lastMonthColLetter + sheetRow + ")"
        : 0;

    var preservedQuota =
      existingSummary.quotas.hasOwnProperty(name) && existingSummary.quotas[name] !== null
        ? existingSummary.quotas[name]
        : "";

    var diffYearFormula =
      "=IF(" +
      quotaYearColLetter +
      sheetRow +
      '=""' +
      sep +
      '""' +
      sep +
      totalYearColLetter +
      sheetRow +
      "-" +
      quotaYearColLetter +
      sheetRow +
      ")";

    rowVals.push(sumYearFormula, preservedQuota, diffYearFormula);
    values.push(rowVals);
  }

  sheet.clearContents();
  sheet.clearNotes();
  sheet.clearFormats();

  ensureSheetSize(sheet, totalRows, totalCols);
  sheet.getRange(1, 1, totalRows, totalCols).setValues(values);
  formatSummaryOrMonthSheet(sheet, totalRows, totalCols, numMonths);

  return {
    monthCount: numMonths,
    teacherCount: sortedNames.length,
  };
}

function readExistingSummaryQuotas(sheet) {
  var quotas = {};
  var subjects = {};
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 3) {
    return { quotas: quotas, subjects: subjects };
  }
  var allValues = sheet.getRange(1, 1, lastRow, lastCol).getValues();
  var headers = allValues[0];
  var quotaColIdx = -1;
  for (var c = 0; c < lastCol; c++) {
    if (String(headers[c] || "").trim() === "Định mức tiết/năm") {
      quotaColIdx = c;
      break;
    }
  }
  for (var r = 1; r < lastRow; r++) {
    var name = normalizeName(allValues[r][1]);
    if (!name) continue;
    subjects[name] = String(allValues[r][2] || "").trim();
    if (quotaColIdx >= 0) {
      quotas[name] = allValues[r][quotaColIdx];
    }
  }
  return { quotas: quotas, subjects: subjects };
}

// ============================================================================
// 2b. SHEET "Theo dõi dạy thay"
// ============================================================================

function syncSubstitutionSheet(ss, week, adjustmentRows) {
  var sheet = ss.getSheetByName(SUB_SHEET_NAME);
  if (!sheet && (!adjustmentRows || adjustmentRows.length === 0)) {
    return 0;
  }
  if (!sheet) {
    sheet = ss.insertSheet(SUB_SHEET_NAME);
  }

  var headers = [
    "Tuần",
    "Ngày bắt đầu",
    "Tháng",
    "Loại điều chỉnh",
    "Thời gian",
    "Lớp",
    "Môn",
    "GV nghỉ / bị trừ",
    "GV dạy thay / được cộng",
    "Số tiết",
    "Lý do / Ghi chú",
    "Nguồn nhập",
  ];
  var numCols = headers.length;
  var targetWeekLabel = String(week.week_label || "Tuần " + week.week_number).trim();

  var keptRows = [];
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow >= 2 && lastCol >= numCols) {
    var oldData = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
    for (var r = 0; r < oldData.length; r++) {
      var wLbl = String(oldData[r][0] || "").trim();
      if (!wLbl) continue;
      if (wLbl !== targetWeekLabel) {
        keptRows.push(oldData[r]);
      }
    }
  }

  for (var i = 0; i < adjustmentRows.length; i++) {
    var a = adjustmentRows[i];
    keptRows.push([
      a.week_label || targetWeekLabel,
      a.monday_date || week.monday_date || "",
      a.month_label || week.month_label || "",
      a.type_label || "Dạy thay",
      a.time_display || "",
      a.class_name || "",
      a.subject_name || "",
      normalizeName(a.absent_teacher || ""),
      normalizeName(a.sub_teacher || ""),
      Number(a.periods_count || 1),
      a.reason || "",
      a.source_note || "Nhập tay",
    ]);
  }

  keptRows.sort(function (a, b) {
    var wa = extractSimpleWeekNumber(a[0]);
    var wb = extractSimpleWeekNumber(b[0]);
    if (wa !== wb) return wa - wb;
    var cmpT = compareVietnameseStrings(String(a[4]), String(b[4]));
    if (cmpT !== 0) return cmpT;
    return compareVietnameseStrings(String(a[7]), String(b[7]));
  });

  var allRows = [headers].concat(keptRows);
  sheet.clearContents();
  sheet.clearNotes();
  sheet.clearFormats();
  ensureSheetSize(sheet, allRows.length, numCols);
  sheet.getRange(1, 1, allRows.length, numCols).setValues(allRows);
  formatSubstitutionSheet(sheet, allRows.length, numCols);
  return adjustmentRows.length;
}

function formatSubstitutionSheet(sheet, totalRows, numCols) {
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(3);

  var fullRange = sheet.getRange(1, 1, totalRows, numCols);
  fullRange
    .setFontFamily("Arial")
    .setFontSize(10)
    .setVerticalAlignment("middle")
    .setBorder(true, true, true, true, true, true, COLOR_BORDER, SpreadsheetApp.BorderStyle.SOLID);

  sheet
    .getRange(1, 1, 1, numCols)
    .setBackground(COLOR_HEADER_BG)
    .setFontColor(COLOR_HEADER_FG)
    .setFontWeight("bold")
    .setHorizontalAlignment("center")
    .setWrap(true);
  sheet.setRowHeight(1, 32);

  if (totalRows > 1) {
    var bodyRows = totalRows - 1;
    var bgColors = [];
    for (var r = 0; r < bodyRows; r++) {
      var bg = r % 2 === 1 ? COLOR_ZEBRA_BG : "#FFFFFF";
      bgColors.push(new Array(numCols).fill(bg));
    }
    sheet.getRange(2, 1, bodyRows, numCols).setBackgrounds(bgColors);
    sheet.getRange(2, 1, bodyRows, 3).setHorizontalAlignment("center");
    sheet.getRange(2, 5, bodyRows, 2).setHorizontalAlignment("center");
    sheet
      .getRange(2, 10, bodyRows, 1)
      .setHorizontalAlignment("right")
      .setNumberFormat("#,##0")
      .setFontWeight("bold");
    sheet.getRange(2, 11, bodyRows, 2).setWrap(true);
  }

  var widths = [82, 105, 135, 165, 125, 78, 115, 195, 195, 78, 290, 210];
  for (var i = 0; i < widths.length; i++) {
    sheet.setColumnWidth(i + 1, widths[i]);
  }
}

// ============================================================================
// 3. SHEET "Chi tiết đối chiếu"
// ============================================================================

function syncAuditSheet(ss, week, detailRows) {
  var sheet = ss.getSheetByName(AUDIT_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(AUDIT_SHEET_NAME);
  }

  var headers = [
    "Tuần",
    "Ngày bắt đầu",
    "Tháng",
    "Họ tên giáo viên",
    "Môn dạy",
    "Nhãn mảnh nguồn",
    "Tên file TKB nguồn",
    "Số tiết TKB",
    "Tiết SH bị trừ",
    "Thực dạy",
    "Chi tiết lớp - thứ/tiết",
  ];
  var numCols = headers.length;
  var targetWeekLabel = String(week.week_label || "Tuần " + week.week_number).trim();

  // Giữ lại các dòng của những tuần khác, xóa sạch các dòng cũ của tuần đang đồng bộ
  var keptRows = [];
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow >= 2 && lastCol >= numCols) {
    var oldData = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
    for (var r = 0; r < oldData.length; r++) {
      var wLbl = String(oldData[r][0] || "").trim();
      if (!wLbl) continue;
      if (wLbl !== targetWeekLabel) {
        keptRows.push(oldData[r]);
      }
    }
  }

  // Thêm các dòng mới của tuần đang đồng bộ
  for (var i = 0; i < detailRows.length; i++) {
    var d = detailRows[i];
    keptRows.push([
      d.week_label || targetWeekLabel,
      d.monday_date || week.monday_date || "",
      d.month_label || week.month_label || "",
      normalizeName(d.teacher_name),
      d.subjects || "",
      d.slot_label || "",
      d.original_filename || "",
      Number(d.tkb_count || 0),
      Number(d.sh_count || 0),
      Number(d.actual_count || 0),
      d.schedule_detail || "",
    ]);
  }

  // Sắp xếp theo Tuần -> Họ tên GV -> Nhãn mảnh nguồn
  keptRows.sort(function (a, b) {
    var wa = extractSimpleWeekNumber(a[0]);
    var wb = extractSimpleWeekNumber(b[0]);
    if (wa !== wb) return wa - wb;
    var cmpName = compareVietnameseStrings(String(a[3]), String(b[3]));
    if (cmpName !== 0) return cmpName;
    return compareVietnameseStrings(String(a[5]), String(b[5]));
  });

  var allRows = [headers].concat(keptRows);
  sheet.clearContents();
  sheet.clearNotes();
  sheet.clearFormats();

  ensureSheetSize(sheet, allRows.length, numCols);
  sheet.getRange(1, 1, allRows.length, numCols).setValues(allRows);
  formatAuditSheet(sheet, allRows.length, numCols);

  return detailRows.length;
}

// ============================================================================
// ĐỊNH DẠNG BẢNG & SẮP XẾP TAB
// ============================================================================

function formatSummaryOrMonthSheet(sheet, tableRows, totalCols, numMiddleCols, statusGrid, drawTopLegend) {
  var headerRowNum = drawTopLegend ? 2 : 1;
  var bodyStartRow = headerRowNum + 1;

  sheet.setFrozenRows(headerRowNum);
  sheet.setFrozenColumns(3);

  // Vẽ thanh chú thích 3 màu cố định ở Dòng 1 (đóng băng cùng tiêu đề để luôn nhìn thấy khi cuộn)
  // Cột A & B cố ý để trống để không ảnh hưởng đọc danh sách giáo viên hay hàm MATCH($B...;$B:$B;0)
  if (drawTopLegend) {
    ensureSheetSize(sheet, headerRowNum + tableRows - 1, Math.max(totalCols, 7));
    sheet
      .getRange(1, 3, 1, 5)
      .setValues([
        [
          "Chú thích màu:",
          "+ Cộng giờ (dạy thay / bù)",
          "- Trừ giờ (nghỉ / nhờ thay)",
          "± Vừa cộng vừa trừ",
          "← Di chuột vào ô có màu để xem chi tiết dạy thay",
        ],
      ])
      .setFontFamily("Arial")
      .setFontSize(9)
      .setVerticalAlignment("middle");
    sheet
      .getRange(1, 3)
      .setFontWeight("bold")
      .setFontStyle("italic")
      .setFontColor("#44546A")
      .setHorizontalAlignment("right");
    sheet
      .getRange(1, 4)
      .setBackground(COLOR_ADJ_ADD_BG)
      .setFontColor(COLOR_ADJ_ADD_FG)
      .setFontWeight("bold")
      .setHorizontalAlignment("center")
      .setWrap(true)
      .setBorder(true, true, true, true, true, true, COLOR_BORDER, SpreadsheetApp.BorderStyle.SOLID);
    sheet
      .getRange(1, 5)
      .setBackground(COLOR_ADJ_DEDUCT_BG)
      .setFontColor(COLOR_ADJ_DEDUCT_FG)
      .setFontWeight("bold")
      .setHorizontalAlignment("center")
      .setWrap(true)
      .setBorder(true, true, true, true, true, true, COLOR_BORDER, SpreadsheetApp.BorderStyle.SOLID);
    sheet
      .getRange(1, 6)
      .setBackground(COLOR_ADJ_MIXED_BG)
      .setFontColor(COLOR_ADJ_MIXED_FG)
      .setFontWeight("bold")
      .setHorizontalAlignment("center")
      .setWrap(true)
      .setBorder(true, true, true, true, true, true, COLOR_BORDER, SpreadsheetApp.BorderStyle.SOLID);
    sheet
      .getRange(1, 7)
      .setFontStyle("italic")
      .setFontColor("#595959")
      .setHorizontalAlignment("left")
      .setWrap(false);
    sheet.setRowHeight(1, 30);
  }

  var fullRange = sheet.getRange(headerRowNum, 1, tableRows, totalCols);
  fullRange
    .setFontFamily("Arial")
    .setFontSize(10)
    .setVerticalAlignment("middle")
    .setBorder(true, true, true, true, true, true, COLOR_BORDER, SpreadsheetApp.BorderStyle.SOLID);

  // Header row
  var headerRange = sheet.getRange(headerRowNum, 1, 1, totalCols);
  headerRange
    .setBackground(COLOR_HEADER_BG)
    .setFontColor(COLOR_HEADER_FG)
    .setFontWeight("bold")
    .setHorizontalAlignment("center")
    .setWrap(true);
  sheet.setRowHeight(headerRowNum, 34);

  if (tableRows > 1) {
    var bodyRows = tableRows - 1;

    // Tô nền xen kẽ + tô 3 màu trạng thái dạy thay cho các ô tuần (nếu có statusGrid)
    var bgColors = [];
    var fontColors = [];
    var fontWeights = [];
    for (var r = 0; r < bodyRows; r++) {
      var rowBg = r % 2 === 1 ? COLOR_ZEBRA_BG : "#FFFFFF";
      var lineBg = [];
      var lineFg = [];
      var lineWeight = [];
      for (var c = 0; c < totalCols; c++) {
        lineBg.push(rowBg);
        lineFg.push("#111111");
        lineWeight.push("normal");
      }
      if (statusGrid && statusGrid[r]) {
        for (var m = 0; m < numMiddleCols; m++) {
          var st = statusGrid[r][m] || "none";
          if (st === "added") {
            lineBg[3 + m] = COLOR_ADJ_ADD_BG;
            lineFg[3 + m] = COLOR_ADJ_ADD_FG;
            lineWeight[3 + m] = "bold";
          } else if (st === "deducted") {
            lineBg[3 + m] = COLOR_ADJ_DEDUCT_BG;
            lineFg[3 + m] = COLOR_ADJ_DEDUCT_FG;
            lineWeight[3 + m] = "bold";
          } else if (st === "mixed") {
            lineBg[3 + m] = COLOR_ADJ_MIXED_BG;
            lineFg[3 + m] = COLOR_ADJ_MIXED_FG;
            lineWeight[3 + m] = "bold";
          }
        }
      }
      // Làm nổi bật 3 cột tổng hợp cuối bảng
      lineBg[totalCols - 3] = COLOR_TOTAL_BG; // Tổng tháng / Tổng cả năm
      lineBg[totalCols - 2] = COLOR_QUOTA_BG; // Định mức (ô nhập tay)
      lineBg[totalCols - 1] = COLOR_DIFF_BG;  // Thừa / Thiếu
      lineWeight[totalCols - 3] = "bold";
      lineWeight[totalCols - 1] = "bold";

      bgColors.push(lineBg);
      fontColors.push(lineFg);
      fontWeights.push(lineWeight);
    }
    var bodyRange = sheet.getRange(bodyStartRow, 1, bodyRows, totalCols);
    bodyRange.setBackgrounds(bgColors);
    bodyRange.setFontColors(fontColors);
    bodyRange.setFontWeights(fontWeights);

    // Căn lề & định dạng số
    sheet.getRange(bodyStartRow, 1, bodyRows, 1).setHorizontalAlignment("center");
    sheet.getRange(bodyStartRow, 2, bodyRows, 2).setHorizontalAlignment("left");
    if (totalCols >= 4) {
      sheet
        .getRange(bodyStartRow, 4, bodyRows, totalCols - 3)
        .setHorizontalAlignment("right")
        .setNumberFormat("#,##0");
    }
  }

  // Chiều rộng cột
  sheet.setColumnWidth(1, 52);  // STT
  sheet.setColumnWidth(2, 210); // Họ tên giáo viên
  sheet.setColumnWidth(3, 145); // Môn dạy
  for (var mc = 0; mc < numMiddleCols; mc++) {
    sheet.setColumnWidth(4 + mc, 145);
  }
  sheet.setColumnWidth(totalCols - 2, 120);
  sheet.setColumnWidth(totalCols - 1, 140);
  sheet.setColumnWidth(totalCols, 125);
}

function bgHexToAdjStatus(hex) {
  var h = String(hex || "").toLowerCase().trim();
  if (h === COLOR_ADJ_ADD_BG.toLowerCase()) return "added";
  if (h === COLOR_ADJ_DEDUCT_BG.toLowerCase()) return "deducted";
  if (h === COLOR_ADJ_MIXED_BG.toLowerCase()) return "mixed";
  return "none";
}

function formatAuditSheet(sheet, totalRows, numCols) {
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(4);

  var fullRange = sheet.getRange(1, 1, totalRows, numCols);
  fullRange
    .setFontFamily("Arial")
    .setFontSize(10)
    .setVerticalAlignment("middle")
    .setBorder(true, true, true, true, true, true, COLOR_BORDER, SpreadsheetApp.BorderStyle.SOLID);

  sheet
    .getRange(1, 1, 1, numCols)
    .setBackground(COLOR_HEADER_BG)
    .setFontColor(COLOR_HEADER_FG)
    .setFontWeight("bold")
    .setHorizontalAlignment("center")
    .setWrap(true);
  sheet.setRowHeight(1, 32);

  if (totalRows > 1) {
    var bodyRows = totalRows - 1;
    var bgColors = [];
    for (var r = 0; r < bodyRows; r++) {
      var bg = r % 2 === 1 ? COLOR_ZEBRA_BG : "#FFFFFF";
      bgColors.push(new Array(numCols).fill(bg));
    }
    sheet.getRange(2, 1, bodyRows, numCols).setBackgrounds(bgColors);
    sheet.getRange(2, 1, bodyRows, 3).setHorizontalAlignment("center");
    sheet.getRange(2, 6, bodyRows, 1).setHorizontalAlignment("center");
    sheet
      .getRange(2, 8, bodyRows, 3)
      .setHorizontalAlignment("right")
      .setNumberFormat("#,##0");
    sheet.getRange(2, 10, bodyRows, 1).setFontWeight("bold");
    sheet.getRange(2, 7, bodyRows, 1).setWrap(true);
    sheet.getRange(2, 11, bodyRows, 1).setWrap(true);
  }

  var widths = [82, 105, 135, 200, 135, 115, 290, 95, 95, 90, 420];
  for (var i = 0; i < widths.length; i++) {
    sheet.setColumnWidth(i + 1, widths[i]);
  }
}

function getSortedMonthSheets(ss) {
  var sheets = ss.getSheets();
  var monthList = [];
  for (var i = 0; i < sheets.length; i++) {
    var name = sheets[i].getName();
    var match = MONTH_SHEET_REGEX.exec(name);
    if (match) {
      monthList.push({
        sheet: sheets[i],
        name: name,
        month: parseInt(match[1], 10),
        year: parseInt(match[2], 10),
      });
    }
  }
  monthList.sort(function (a, b) {
    if (a.year !== b.year) return a.year - b.year;
    return a.month - b.month;
  });
  return monthList;
}

function reorderSheets(ss) {
  var pos = 1;
  var summary = ss.getSheetByName(SUMMARY_SHEET_NAME);
  if (summary) {
    ss.setActiveSheet(summary);
    ss.moveActiveSheet(pos++);
  }
  var months = getSortedMonthSheets(ss);
  for (var i = 0; i < months.length; i++) {
    ss.setActiveSheet(months[i].sheet);
    ss.moveActiveSheet(pos++);
  }
  var subSheet = ss.getSheetByName(SUB_SHEET_NAME);
  if (subSheet) {
    ss.setActiveSheet(subSheet);
    ss.moveActiveSheet(pos++);
  }
  var audit = ss.getSheetByName(AUDIT_SHEET_NAME);
  if (audit) {
    ss.setActiveSheet(audit);
    ss.moveActiveSheet(pos++);
  }
  var stateSheet = ss.getSheetByName(STATE_SHEET_NAME);
  if (stateSheet) {
    // Đảm bảo sheet lưu vết luôn nằm cuối và ở trạng thái ẩn
    if (ss.getSheets().length > 1) {
      stateSheet.hideSheet();
    }
  }
}

// ============================================================================
// 4. SHEET ẨN LƯU VẾT TRẠNG THÁI CHUNG CHO WEB ONLINE ("_TKB_LuuVet")
// ============================================================================

function handlePullState(ss) {
  var sheet = ss.getSheetByName(STATE_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) {
    return { ok: true, exists: false, rows: [] };
  }
  var lastRow = sheet.getLastRow();
  var raw = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
  var rows = [];
  for (var i = 0; i < raw.length; i++) {
    var rType = String(raw[i][0] || "").trim();
    if (!rType) continue;
    rows.push([
      rType,
      String(raw[i][1] || ""),
      String(raw[i][2] || ""),
      Number(raw[i][3] || 0),
      String(raw[i][4] || ""),
      String(raw[i][5] || ""),
    ]);
  }
  return { ok: true, exists: rows.length > 0, rows: rows };
}

function handlePushState(ss, stateRows) {
  var sheet = ss.getSheetByName(STATE_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(STATE_SHEET_NAME);
  }
  var header = ["record_type", "key1", "key2", "chunk_idx", "meta_json", "chunk_data"];
  var allRows = [header];
  for (var i = 0; i < stateRows.length; i++) {
    var row = stateRows[i];
    allRows.push([
      String(row[0] || ""),
      String(row[1] || ""),
      String(row[2] || ""),
      Number(row[3] || 0),
      String(row[4] || ""),
      String(row[5] || ""),
    ]);
  }
  sheet.clearContents();
  ensureSheetSize(sheet, allRows.length, 6);
  // Định dạng dạng text thuần để Google Sheets không tự biến đổi số/ngày/công thức trong chuỗi JSON
  sheet.getRange(1, 1, allRows.length, 6).setNumberFormat("@").setValues(allRows);
  if (ss.getSheets().length > 1 && !sheet.isSheetHidden()) {
    sheet.hideSheet();
  }
  return { ok: true, savedRows: stateRows.length };
}

function removeDefaultEmptySheetIfUnused(ss) {
  if (ss.getSheets().length <= 1) return;
  var candidates = ["Sheet1", "Trang tính1"];
  for (var i = 0; i < candidates.length; i++) {
    var s = ss.getSheetByName(candidates[i]);
    if (s && s.getLastRow() === 0 && s.getLastColumn() === 0) {
      ss.deleteSheet(s);
    }
  }
}

// ============================================================================
// HÀM TIỆN ÍCH
// ============================================================================

function normalizeName(str) {
  if (str === null || str === undefined) return "";
  var s = String(str);
  if (typeof s.normalize === "function") {
    s = s.normalize("NFC");
  }
  return s.replace(/\s+/g, " ").trim();
}

function mergeSubjects(existingStr, incomingStr) {
  var deptFallbackNames = {
    "toán tin": true,
    "lý hóa sinh": true,
    "văn": true,
    "xã hội": true,
    "ngoại ngữ": true,
    "bộ môn chung": true,
    "thể chất": true,
    "dự bị đh": true,
  };
  var parts = [];
  var seen = {};
  var rawList = String(existingStr || "")
    .split(",")
    .concat(String(incomingStr || "").split(","));
  for (var i = 0; i < rawList.length; i++) {
    var item = normalizeName(rawList[i]);
    if (!item) continue;
    var key = item.toLowerCase();
    if (!seen[key]) {
      seen[key] = true;
      parts.push(item);
    }
  }
  // Nếu đã có môn dạy cụ thể (VD: Toán, Vật lí) thì bỏ nhãn Tổ chuyên môn fallback & Sinh hoạt
  if (parts.length > 1) {
    var specific = parts.filter(function (p) {
      var low = p.toLowerCase();
      return low !== "sinh hoạt" && !deptFallbackNames[low];
    });
    if (specific.length > 0) {
      return specific.join(", ");
    }
  }
  return parts.join(", ");
}

function extractWeekNumber(header) {
  var m = WEEK_HEADER_REGEX.exec(String(header || "").trim());
  return m ? parseInt(m[1], 10) : -1;
}

function extractSimpleWeekNumber(label) {
  var m = /(\d+)/.exec(String(label || ""));
  return m ? parseInt(m[1], 10) : 9999;
}

function parseWeekDateSortKey(header) {
  var m = WEEK_HEADER_REGEX.exec(String(header || "").trim());
  if (!m) return { ts: 9999999999999, weekNum: 9999 };
  var weekNum = parseInt(m[1], 10);
  var dd = parseInt(m[2], 10);
  var mm = parseInt(m[3], 10);
  var yyyy = parseInt(m[4], 10);
  var ts = new Date(yyyy, mm - 1, dd).getTime();
  return { ts: ts, weekNum: weekNum };
}

function compareWeekHeaders(a, b) {
  var ka = parseWeekDateSortKey(a);
  var kb = parseWeekDateSortKey(b);
  if (ka.ts !== kb.ts) return ka.ts - kb.ts;
  return ka.weekNum - kb.weekNum;
}

function compareVietnameseStrings(a, b) {
  return String(a).localeCompare(String(b), "vi", { sensitivity: "base" });
}

function colToLetter(colNum) {
  var temp = "";
  var col = colNum;
  while (col > 0) {
    var rem = (col - 1) % 26;
    temp = String.fromCharCode(65 + rem) + temp;
    col = Math.floor((col - rem - 1) / 26);
  }
  return temp;
}

function getFormulaArgSeparator(ss) {
  // Google Sheets theo ngôn ngữ Việt Nam (vi_VN) hoặc các nước dùng dấu phẩy thập phân
  // bắt buộc dùng dấu chấm phẩy ";" làm dấu phân cách đối số trong công thức (nếu dùng "," sẽ báo #ERROR!).
  var locale = String(ss.getSpreadsheetLocale() || "vi_VN").toLowerCase();
  var lang = locale.split(/[_-]/)[0];
  var commaArgLangs = { en: true, ja: true, ko: true, zh: true, th: true, ms: true, tl: true };
  return commaArgLangs[lang] ? "," : ";";
}

/**
 * Hàm tiện ích chạy 1 lần trực tiếp trong Apps Script (nếu muốn sửa ngay toàn bộ ô #ERROR! cũ
 * trên các sheet đã đồng bộ trước đó mà không cần đồng bộ lại từng tuần).
 */
function fixAllFormulasNow() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sep = getFormulaArgSeparator(ss);
  var months = getSortedMonthSheets(ss);
  for (var i = 0; i < months.length; i++) {
    var sh = months[i].sheet;
    var lastRow = sh.getLastRow();
    var lastCol = sh.getLastColumn();
    if (lastRow < 2 || lastCol < 6) continue;
    var scanRows = Math.min(lastRow, 3);
    var topRows = sh.getRange(1, 1, scanRows, lastCol).getValues();
    var hIdx = findMonthHeaderRowIndex(topRows);
    var dataStartRow = hIdx + 2;
    if (lastRow < dataStartRow) continue;
    var colB = sh.getRange(dataStartRow, 2, lastRow - dataStartRow + 1, 1).getValues();
    var teacherRowCount = 0;
    for (var idxB = 0; idxB < colB.length; idxB++) {
      if (normalizeName(colB[idxB][0])) {
        teacherRowCount = idxB + 1;
      }
    }
    if (teacherRowCount < 1) continue;
    var totalColLetter = colToLetter(lastCol - 2);
    var quotaColLetter = colToLetter(lastCol - 1);
    var diffFormulas = [];
    for (var r = dataStartRow; r < dataStartRow + teacherRowCount; r++) {
      diffFormulas.push([
        "=IF(" +
          quotaColLetter +
          r +
          '=""' +
          sep +
          '""' +
          sep +
          totalColLetter +
          r +
          "-" +
          quotaColLetter +
          r +
          ")",
      ]);
    }
    sh.getRange(dataStartRow, lastCol, teacherRowCount, 1).setFormulas(diffFormulas);
  }
  rebuildSummarySheet(ss);
  SpreadsheetApp.flush();
}

function ensureSheetSize(sheet, rows, cols) {
  if (sheet.getMaxRows() < rows) {
    sheet.insertRowsAfter(sheet.getMaxRows(), rows - sheet.getMaxRows());
  }
  if (sheet.getMaxColumns() < cols) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), cols - sheet.getMaxColumns());
  }
}
