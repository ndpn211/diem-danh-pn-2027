/**
 * Google Apps Script — Kiến trúc đồng bộ SIÊU NHANH (chạm đâu ghi đó)
 * cho Web App Điểm Danh PN 2027 ↔ `Bản sao của DA02_PN16_TAN_PHU_2027`.
 *
 * Nguyên tắc AN TOÀN TUYỆT ĐỐI (né công thức & cột khóa):
 *  1. `TẠO MÃ ĐỊNH DANH`: CHỈ ghi `B7:D520` (Họ tên, Phái, Năm sinh) và `G7:I520` (Trạng thái, Địa chỉ, SĐT).
 *  2. `ĐẶT TÊN TỔ NHỎ`  : CHỈ ghi `B2:C21` (Tên tổ nhỏ, Phụ trách).
 *  3. `DANH SÁCH CHÍNH` : CHỈ ghi `A7:D500` và `P7:AMI500`.
 *     - TỰ ĐỘNG BỎ QUA cột công thức `E:J`, cột khóa `K:L`, `AC:AD`,
 *       các cột mảng `=BYROW` / `=ARRAYFORMULA` ở hàng 7, và MỌI ô có `getFormulas() !== ""`.
 *  4. Mọi thao tác ghi từng ô/cột đều bọc `try/catch`: gặp ô/cột khóa bảo vệ
 *     sẽ tự động bỏ qua, không báo lỗi đỏ làm dừng script.
 *
 * Các chế độ hỗ trợ:
 *  - `doGet(e)`                 : Trả về danh sách thành viên, tổ nhỏ, mã định danh & bản đồ cột tuần gọn nhẹ (chỉ đọc đến `getLastRow()`).
 *  - `action: "ping"`           : Kiểm tra kết nối & 3 tab mục tiêu.
 *  - `action: "getData"`        : Đọc dữ liệu gọn nhẹ tương tự `doGet` (qua POST kèm `secret`).
 *  - `action: "upsertCells"`    : Ghi trực tiếp mảng các ô `{ sheet, a1, value }` hoặc `{ sheet, row, col, value }` (hoặc tra theo `memberCode`).
 *  - `action: "syncWeek"`       : Chỉ ghi đúng 1 tuần đang chọn trên `DANH SÁCH CHÍNH` (chỉ đọc đến `getLastRow()`).
 *
 * Cách cài đặt / cập nhật:
 *  1. Mở `Bản sao của DA02_PN16_TAN_PHU_2027` -> Tiện ích mở rộng -> Apps Script.
 *  2. Dán toàn bộ file này vào Code.gs và lưu lại.
 *  3. Đổi `DEFAULT_SYNC_SECRET` (hoặc đặt Script Property `SYNC_SECRET`).
 *  4. Triển khai -> Quản lý các bản triển khai -> Chỉnh sửa -> Phiên bản mới -> Triển khai.
 */

var DEFAULT_SYNC_SECRET = 'DOI_MA_BI_MAT_TAI_DAY_2027';

// Column index helpers (1-based)
function colToLetter_(col) {
  var letter = '';
  while (col > 0) {
    var temp = (col - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    col = Math.floor((col - temp - 1) / 26);
  }
  return letter;
}

function letterToCol_(letter) {
  var clean = String(letter || '').trim().toUpperCase();
  var col = 0;
  for (var i = 0; i < clean.length; i++) {
    var code = clean.charCodeAt(i);
    if (code < 65 || code > 90) return -1;
    col = col * 26 + (code - 64);
  }
  return col;
}

function parseA1_(a1) {
  var m = String(a1 || '').trim().toUpperCase().match(/^([A-Z]+)(\d+)$/);
  if (!m) return null;
  return {
    col: letterToCol_(m[1]),
    row: parseInt(m[2], 10),
    colLetter: m[1],
  };
}

// Blocked columns on DANH SÁCH CHÍNH: E:J (5..10), K:L (11..12), AC:AD (29..30)
var BLOCKED_MAIN_COLS_ = (function () {
  var map = {};
  var ranges = [[5, 10], [11, 12], [29, 30]];
  for (var r = 0; r < ranges.length; r++) {
    for (var c = ranges[r][0]; c <= ranges[r][1]; c++) {
      map[c] = true;
    }
  }
  return map;
})();

var MIN_MAIN_WEEK_COL_ = letterToCol_('P');   // 16
var MAX_MAIN_WEEK_COL_ = letterToCol_('AMI'); // 919

function getConfiguredSecret_() {
  var props = PropertiesService.getScriptProperties();
  var fromProps = props.getProperty('SYNC_SECRET');
  return (fromProps && fromProps.trim()) ? fromProps.trim() : DEFAULT_SYNC_SECRET;
}

function jsonResponse_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Strictly checks whether (sheetName, row, col) is inside the allowed unlocked ranges:
 *  - TẠO MÃ ĐỊNH DANH : B7:D520, G7:I520
 *  - ĐẶT TÊN TỔ NHỎ   : B2:C21
 *  - DANH SÁCH CHÍNH  : A7:D500, P7:AMI500 (excluding E:J, K:L, AC:AD)
 */
function isCellAllowed_(sheetName, row, col) {
  if (!row || !col || row < 1 || col < 1) return false;

  if (sheetName === 'TẠO MÃ ĐỊNH DANH') {
    if (row < 7 || row > 520) return false;
    return (col >= 2 && col <= 4) || (col >= 7 && col <= 9);
  }

  if (sheetName === 'ĐẶT TÊN TỔ NHỎ') {
    return row >= 2 && row <= 21 && (col === 2 || col === 3);
  }

  if (sheetName === 'DANH SÁCH CHÍNH') {
    if (row < 7 || row > 500) return false;
    if (BLOCKED_MAIN_COLS_[col]) return false;
    if (col >= 1 && col <= 4) return true;
    return col >= MIN_MAIN_WEEK_COL_ && col <= MAX_MAIN_WEEK_COL_;
  }

  return false;
}

/**
 * Detects whether a column on DANH SÁCH CHÍNH has a spilled array formula (BYROW / ARRAYFORMULA)
 * starting at row 7 so we never overwrite a spilled cell in row 8..500.
 */
function isSpilledFormulaColumn_(sheet, sheetName, col, cache) {
  if (sheetName !== 'DANH SÁCH CHÍNH' || col < MIN_MAIN_WEEK_COL_) return false;
  var key = sheetName + ':' + col;
  if (cache[key] !== undefined) return cache[key];
  try {
    var f7 = String(sheet.getRange(7, col).getFormula() || '').trim().toUpperCase();
    var isSpill = f7.indexOf('=BYROW') === 0 || f7.indexOf('=ARRAYFORMULA') === 0;
    cache[key] = isSpill;
    return isSpill;
  } catch (err) {
    cache[key] = false;
    return false;
  }
}

/**
 * Reads row 2 of DANH SÁCH CHÍNH (P2:AMI2) once to build a map of week labels -> startCol.
 */
function readWeekColumnMap_(mainSheet) {
  var lastCol = Math.min(MAX_MAIN_WEEK_COL_, mainSheet.getLastColumn());
  if (lastCol < MIN_MAIN_WEEK_COL_) return [];
  var width = lastCol - MIN_MAIN_WEEK_COL_ + 1;
  var headerRow2 = mainSheet.getRange(2, MIN_MAIN_WEEK_COL_, 1, width).getValues()[0];
  var weeks = [];
  for (var i = 0; i < headerRow2.length; i++) {
    var label = String(headerRow2[i] || '').trim();
    if (!label) continue;
    if (/^TUẦN\s+\d+/i.test(label)) {
      var col = MIN_MAIN_WEEK_COL_ + i;
      weeks.push({
        label: label,
        startCol: col,
        colLetter: colToLetter_(col),
      });
    }
  }
  return weeks;
}

/**
 * Finds the starting column of a week in `DANH SÁCH CHÍNH` row 2.
 */
function resolveWeekStartCol_(mainSheet, query, cachedWeeks) {
  if (query.startCol && Number(query.startCol) >= MIN_MAIN_WEEK_COL_) {
    return Number(query.startCol);
  }
  if (query.weekColLetter) {
    var c = letterToCol_(query.weekColLetter);
    if (c >= MIN_MAIN_WEEK_COL_) return c;
  }

  var weeks = cachedWeeks || readWeekColumnMap_(mainSheet);
  var targetLabel = String(query.weekLabel || '').trim().toUpperCase();
  var targetDateRange = String(query.dateRange || '').trim();

  if (targetLabel) {
    for (var i = 0; i < weeks.length; i++) {
      if (weeks[i].label.toUpperCase() === targetLabel) {
        return weeks[i].startCol;
      }
    }
  }

  if (targetDateRange) {
    for (var j = 0; j < weeks.length; j++) {
      if (weeks[j].label.indexOf(targetDateRange) !== -1) {
        return weeks[j].startCol;
      }
    }
  }

  // Fallback: extract (dd/mm/yyyy - dd/mm/yyyy) from weekLabel
  var rangeMatch = targetLabel.match(/(\d{2}\/\d{2}\/\d{4}\s*-\s*\d{2}\/\d{2}\/\d{4})/);
  if (rangeMatch) {
    var norm = rangeMatch[1].replace(/\s+/g, ' ');
    for (var k = 0; k < weeks.length; k++) {
      if (weeks[k].label.replace(/\s+/g, ' ').indexOf(norm) !== -1) {
        return weeks[k].startCol;
      }
    }
  }

  return -1;
}

function normalizeCode_(val) {
  return String(val || '').trim().replace(/\s+/g, '').toUpperCase();
}

function normalizeName_(val) {
  return String(val || '').trim().replace(/\s+/g, ' ').toLowerCase();
}

/**
 * Auto-detects the `MÃ ĐỊNH DANH` column on `DANH SÁCH CHÍNH` by checking row 4 headers
 * (e.g. col M = 13 on `Bản sao của DA02_PN16_TAN_PHU_2027`, or col C = 3 on layouts that place it in C).
 */
function detectMainIdColumn_(sheet) {
  try {
    var headers = sheet.getRange(4, 1, 1, 15).getValues()[0];
    for (var i = 0; i < headers.length; i++) {
      var h = String(headers[i] || '')
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .replace(/đ/g, 'd')
        .replace(/Đ/g, 'D')
        .toUpperCase()
        .replace(/\s+/g, ' ')
        .trim();
      if (h.indexOf('MA DINH DANH') !== -1) {
        return i + 1;
      }
    }
    // Fallback: inspect sample cells in col M (13) vs col C (3)
    var sampleRows = Math.min(20, Math.max(1, sheet.getLastRow() - 6));
    var colM = sheet.getRange(7, 13, sampleRows, 1).getValues();
    var colC = sheet.getRange(7, 3, sampleRows, 1).getValues();
    var codeRe = /^[A-Z]{2,8}[-_]\d+/i;
    var mHits = 0;
    var cHits = 0;
    for (var r = 0; r < sampleRows; r++) {
      if (codeRe.test(String(colM[r][0] || '').trim())) mHits++;
      if (codeRe.test(String(colC[r][0] || '').trim())) cHits++;
    }
    if (cHits > mHits) return 3;
    return 13;
  } catch (err) {
    return 13;
  }
}

/**
 * Builds dynamic row lookup maps (`maDinhDanh -> actualRow`, unique `fullName -> actualRow`)
 * strictly from row 7 to `Math.min(maxRow, sheet.getLastRow())` WITHOUT pre-filtering blank rows.
 */
function buildMemberRowLookup_(sheet, sheetName) {
  var maxRow = sheetName === 'TẠO MÃ ĐỊNH DANH' ? 520 : 500;
  var lastRow = Math.min(maxRow, sheet.getLastRow());
  var byCode = {};
  var byName = {};
  var duplicateNames = {};
  var codeCol = sheetName === 'TẠO MÃ ĐỊNH DANH' ? 1 : detectMainIdColumn_(sheet);
  var nameCol = sheetName === 'TẠO MÃ ĐỊNH DANH' ? 2 : 5; // B vs E

  if (lastRow < 7) {
    return {
      byCode: byCode,
      byName: byName,
      duplicateNames: duplicateNames,
      lastRow: 6,
      codeCol: codeCol,
      nameCol: nameCol,
    };
  }

  var numRows = lastRow - 7 + 1;
  var codes = sheet.getRange(7, codeCol, numRows, 1).getValues();
  var names = sheet.getRange(7, nameCol, numRows, 1).getValues();

  for (var i = 0; i < numRows; i++) {
    var rowNum = 7 + i; // Exact sheet row (1-based), blank rows preserved!
    var c = normalizeCode_(codes[i][0]);
    var n = normalizeName_(names[i][0]);
    if (c && byCode[c] === undefined) {
      byCode[c] = rowNum;
    }
    if (n) {
      if (byName[n] !== undefined || duplicateNames[n]) {
        duplicateNames[n] = true;
        delete byName[n];
      } else {
        byName[n] = rowNum;
      }
    }
  }

  return {
    byCode: byCode,
    byName: byName,
    duplicateNames: duplicateNames,
    lastRow: lastRow,
    codeCol: codeCol,
    nameCol: nameCol,
  };
}

/**
 * Resolves exact sheet row strictly by `maDinhDanh` (or unique `fullName` ONLY when `maDinhDanh` is empty).
 * Never guesses or falls back to a fixed row number if `maDinhDanh` does not match!
 */
function resolveMemberRow_(item, lk, report, sheetName) {
  var rawCode = item.maDinhDanh || item.memberCode || item.memberId || '';
  var codeKey = normalizeCode_(rawCode);
  var nameKey = normalizeName_(item.fullName || '');

  if (codeKey) {
    if (lk.byCode[codeKey] !== undefined) {
      return lk.byCode[codeKey];
    }
    report.warnings.push(
      'Không tìm thấy mã định danh "' + rawCode + '" (cột ' + colToLetter_(lk.codeCol) + ') trên ' + sheetName + ' — đã bỏ qua để tránh ghi nhầm dòng.'
    );
    return -1;
  }

  if (nameKey) {
    if (lk.duplicateNames[nameKey]) {
      report.warnings.push(
        'Trùng họ tên "' + item.fullName + '" trên ' + sheetName + ' và thiếu mã định danh — đã bỏ qua để tránh ghi nhầm người.'
      );
      return -1;
    }
    if (lk.byName[nameKey] !== undefined) {
      return lk.byName[nameKey];
    }
    report.warnings.push(
      'Không tìm thấy "' + item.fullName + '" trên ' + sheetName + ' — đã bỏ qua.'
    );
    return -1;
  }

  report.warnings.push(
    'Thiếu mã định danh (maDinhDanh) khi ghi vào ' + sheetName + ' — đã bỏ qua để tránh lệch dòng.'
  );
  return -1;
}

/**
 * Safely writes a single column slice [startRow .. startRow + values2D.length - 1]
 * strictly skipping formula cells, BYROW/ARRAYFORMULA columns, and protected columns via try/catch.
 */
function safeWriteColumn_(sheet, sheetName, colIndex, startRow, values2D, report, spillCache) {
  var numRows = values2D.length;
  if (numRows <= 0) return 0;

  var colLetter = colToLetter_(colIndex);
  var endRow = startRow + numRows - 1;
  var rangeA1 = colLetter + startRow + ':' + colLetter + endRow;

  if (!isCellAllowed_(sheetName, startRow, colIndex) || !isCellAllowed_(sheetName, endRow, colIndex)) {
    report.skippedProtected.push(sheetName + '!' + rangeA1 + ' (ngoài vùng mở khóa)');
    return 0;
  }

  if (isSpilledFormulaColumn_(sheet, sheetName, colIndex, spillCache)) {
    report.skippedFormulas += numRows;
    report.skippedProtected.push(sheetName + '!' + rangeA1 + ' (cột công thức mảng)');
    return 0;
  }

  try {
    var range = sheet.getRange(startRow, colIndex, numRows, 1);
    var formulas = range.getFormulas();
    var current = range.getValues();
    var merged = [];
    var writtenCount = 0;
    var formulaSkipped = 0;

    for (var i = 0; i < numRows; i++) {
      var hasFormula = formulas[i] && String(formulas[i][0] || '').trim() !== '';
      if (hasFormula) {
        merged.push([current[i][0]]);
        formulaSkipped++;
      } else {
        var nextVal = values2D[i][0];
        merged.push([nextVal === undefined ? current[i][0] : nextVal]);
        writtenCount++;
      }
    }

    range.setValues(merged);

    if (formulaSkipped > 0) {
      report.skippedFormulas += formulaSkipped;
    }
    if (writtenCount > 0) {
      report.updatedRanges.push(sheetName + '!' + rangeA1);
    }
    return writtenCount;
  } catch (err) {
    report.skippedProtected.push(
      sheetName + '!' + rangeA1 + ' (' + (err && err.message ? err.message : 'locked') + ')'
    );
    return 0;
  }
}

/**
 * Mode 1: `action: "upsertCells"`
 * Fast cell-level upsert (chạm đâu ghi đó).
 * For `DANH SÁCH CHÍNH` & `TẠO MÃ ĐỊNH DANH`:
 *   - NEVER trusts a fixed `row` from the App — ALWAYS resolves `rowThựcTế` dynamically via `maDinhDanh`!
 * For `ĐẶT TÊN TỔ NHỎ`:
 *   - Allows `{ sheet, row, col, value }` or `{ sheet, a1, value }` inside `B2:C21`.
 */
function handleUpsertCells_(ss, body) {
  var cells = Array.isArray(body.cells) ? body.cells : [];
  var report = {
    written: 0,
    updatedRanges: [],
    skippedFormulas: 0,
    skippedProtected: [],
    warnings: [],
  };

  if (cells.length === 0) {
    return report;
  }

  var sheetCache = {};
  var lookupCache = {};
  var weekColumnsCache = null;
  var spillCache = {};

  function getSheetCached_(name) {
    if (sheetCache[name] === undefined) {
      sheetCache[name] = ss.getSheetByName(name) || null;
    }
    return sheetCache[name];
  }

  for (var i = 0; i < cells.length; i++) {
    var item = cells[i];
    if (!item || !item.sheet) continue;
    var sheetName = String(item.sheet).trim();
    var sheet = getSheetCached_(sheetName);
    if (!sheet) {
      report.warnings.push('Không tìm thấy tab "' + sheetName + '".');
      continue;
    }

    var isMemberSheet = sheetName === 'DANH SÁCH CHÍNH' || sheetName === 'TẠO MÃ ĐỊNH DANH';
    var row = isMemberSheet ? 0 : (Number(item.row) || 0);
    var col = Number(item.col) || 0;

    if (item.a1) {
      var parsed = parseA1_(item.a1);
      if (parsed) {
        if (!isMemberSheet) row = parsed.row;
        col = parsed.col;
      }
    }

    if (!col && item.colLetter) {
      col = letterToCol_(item.colLetter);
    }

    // Resolve column from weekLabel + meetingOffset on DANH SÁCH CHÍNH
    if (!col && sheetName === 'DANH SÁCH CHÍNH' && (item.weekLabel || item.dateRange || item.weekColLetter || item.startCol)) {
      if (!weekColumnsCache) {
        weekColumnsCache = readWeekColumnMap_(sheet);
      }
      var startCol = resolveWeekStartCol_(sheet, item, weekColumnsCache);
      var offset = Number(item.meetingOffset);
      if (startCol >= MIN_MAIN_WEEK_COL_ && !isNaN(offset) && offset >= 0 && offset <= 12) {
        col = startCol + offset;
      }
    }

    // ALWAYS resolve actual row dynamically from live Sheet for member sheets (never trust fixed row!)
    if (isMemberSheet) {
      if (!lookupCache[sheetName]) {
        lookupCache[sheetName] = buildMemberRowLookup_(sheet, sheetName);
      }
      row = resolveMemberRow_(item, lookupCache[sheetName], report, sheetName);
      if (row < 7) {
        continue;
      }
    }

    if (!row || !col) {
      report.warnings.push('Bỏ qua ô không xác định vị trí tại ' + sheetName + ' (' + (item.maDinhDanh || item.memberCode || item.fullName || item.a1 || '?') + ').');
      continue;
    }

    var a1Label = colToLetter_(col) + row;

    // Strict unlocked range guard
    if (!isCellAllowed_(sheetName, row, col)) {
      report.skippedProtected.push(sheetName + '!' + a1Label + ' (ngoài vùng mở khóa)');
      continue;
    }

    // Protect spilled array formula columns (BYROW / ARRAYFORMULA)
    if (isSpilledFormulaColumn_(sheet, sheetName, col, spillCache)) {
      report.skippedFormulas++;
      report.skippedProtected.push(sheetName + '!' + a1Label + ' (cột công thức mảng)');
      continue;
    }

    try {
      var cell = sheet.getRange(row, col);
      var existingFormula = String(cell.getFormula() || '').trim();
      if (existingFormula !== '') {
        report.skippedFormulas++;
        continue;
      }
      var nextVal = item.value === undefined || item.value === null ? '' : item.value;
      cell.setValue(nextVal);
      report.written++;
      report.updatedRanges.push(sheetName + '!' + a1Label);
    } catch (err) {
      report.skippedProtected.push(
        sheetName + '!' + a1Label + ' (' + (err && err.message ? err.message : 'locked') + ')'
      );
    }
  }

  return report;
}

/**
 * Mode 2: `action: "syncWeek"`
 * Syncs ONLY the selected week on `DANH SÁCH CHÍNH` (reads only up to getLastRow()).
 * Strictly resolves each member's row via `maDinhDanh` (never fixed row index!).
 */
function handleSyncWeek_(ss, body) {
  var report = {
    updatedRanges: [],
    skippedProtected: [],
    skippedFormulas: 0,
    warnings: [],
    matchedMembers: 0,
    writtenCells: 0,
    weekStartCol: -1,
    weekColLetter: '',
  };

  var sheet = ss.getSheetByName('DANH SÁCH CHÍNH');
  if (!sheet) {
    report.warnings.push('Không tìm thấy tab "DANH SÁCH CHÍNH".');
    return report;
  }

  var startCol = resolveWeekStartCol_(sheet, body, null);
  if (startCol < MIN_MAIN_WEEK_COL_ || startCol > MAX_MAIN_WEEK_COL_) {
    report.warnings.push(
      'Không tìm thấy cột tuần "' + (body.weekLabel || body.dateRange || body.weekKey || '') + '" trên hàng 2 của DANH SÁCH CHÍNH.'
    );
    return report;
  }

  report.weekStartCol = startCol;
  report.weekColLetter = colToLetter_(startCol);

  var lookup = buildMemberRowLookup_(sheet, 'DANH SÁCH CHÍNH');
  if (lookup.lastRow < 7) {
    report.warnings.push('DANH SÁCH CHÍNH chưa có dòng thành viên (hàng >= 7).');
    return report;
  }

  var startRow = 7;
  var numRows = lookup.lastRow - startRow + 1;
  var rows = Array.isArray(body.rows) ? body.rows : [];
  if (rows.length === 0) {
    return report;
  }

  // Offset map within a 15-column week block on DANH SÁCH CHÍNH:
  // +0: CN, +1: P.Â, +2: ĐI TG, +3: ĐƯỢC TG, +4: TỔ, +5: BC, +6: NTT, +7..+12: NCSS (T2..T7)
  // (+13 and +14 are BYROW formula columns — NEVER written!)
  var fieldDefs = [
    { offset: 0, key: 'cn' },
    { offset: 1, key: 'pa' },
    { offset: 2, key: 'diTg' },
    { offset: 3, key: 'duocTg' },
    { offset: 4, key: 'tn' },
    { offset: 5, key: 'bc' },
    { offset: 6, key: 'ntt' },
  ];

  // If caller requests NCSS columns (+7..+12), include them too
  if (body.includeNcss !== false) {
    for (var d = 7; d <= 12; d++) {
      fieldDefs.push({ offset: d, key: 'ncss' });
    }
  }

  // Optional single-column filter
  if (body.meetingOffset !== undefined && body.meetingOffset !== null && body.meetingOffset !== '') {
    var singleOff = Number(body.meetingOffset);
    fieldDefs = fieldDefs.filter(function (f) { return f.offset === singleOff; });
  }

  // Strictly match each record by maDinhDanh (or unique fullName if maDinhDanh omitted)
  var matchedRowIndices = [];
  var seenRow = {};
  for (var r = 0; r < rows.length; r++) {
    var rec = rows[r];
    var rowNum = resolveMemberRow_(rec, lookup, report, 'DANH SÁCH CHÍNH');
    if (rowNum >= startRow && rowNum <= lookup.lastRow) {
      matchedRowIndices.push({ idx: rowNum - startRow, rec: rec });
      if (!seenRow[rowNum]) {
        seenRow[rowNum] = true;
        report.matchedMembers++;
      }
    }
  }

  var spillCache = {};
  for (var f = 0; f < fieldDefs.length; f++) {
    var def = fieldDefs[f];
    var colIdx = startCol + def.offset;
    if (!isCellAllowed_('DANH SÁCH CHÍNH', startRow, colIdx)) {
      report.skippedProtected.push('DANH SÁCH CHÍNH!' + colToLetter_(colIdx) + ' (cột khóa)');
      continue;
    }

    try {
      var colVals = sheet.getRange(startRow, colIdx, numRows, 1).getValues();
      var dirty = false;
      for (var m = 0; m < matchedRowIndices.length; m++) {
        var entry = matchedRowIndices[m];
        var v = entry.rec[def.key];
        if (v !== undefined) {
          var normalized = (v === 1 || v === true || v === '1') ? 1 : '';
          if (colVals[entry.idx][0] !== normalized) {
            colVals[entry.idx] = [normalized];
            dirty = true;
          }
        }
      }
      if (dirty) {
        var written = safeWriteColumn_(sheet, 'DANH SÁCH CHÍNH', colIdx, startRow, colVals, report, spillCache);
        report.writtenCells += written;
      }
    } catch (err) {
      report.skippedProtected.push(
        'DANH SÁCH CHÍNH!' + colToLetter_(colIdx) + ' (' + (err && err.message ? err.message : 'locked') + ')'
      );
    }
  }

  return report;
}

/**
 * Lightweight data reader for `doGet` and `action: "getData"`:
 * Reads ONLY up to `getLastRow()` on each of the 3 tabs.
 * Preserves exact 1-based sheet row numbers (starting from row 7) WITHOUT pre-filtering blank rows.
 */
function buildLightweightSnapshot_(ss) {
  var result = {
    ok: true,
    service: 'Diem Danh PN 2027 — Fast Sheet Sync (maDinhDanh-locked upsertCells + syncWeek)',
    spreadsheetName: ss.getName(),
    allowedRanges: {
      'TẠO MÃ ĐỊNH DANH': ['B7:D520', 'G7:I520'],
      'ĐẶT TÊN TỔ NHỎ': ['B2:C21'],
      'DANH SÁCH CHÍNH': ['A7:D500', 'P7:AMI500 (né E:J, K:L, AC:AD & công thức)'],
    },
    smallGroups: [],
    idDirectory: [],
    members: [],
    weekColumns: [],
    mainIdColLetter: 'M',
    timestamp: new Date().toISOString(),
  };

  // 1. ĐẶT TÊN TỔ NHỎ (A2:D{lastRow}, max row 21) via getDisplayValues()
  var groupNameByIndex = {};
  var grpSheet = ss.getSheetByName('ĐẶT TÊN TỔ NHỎ');
  if (grpSheet) {
    var grpLast = Math.min(21, grpSheet.getLastRow());
    if (grpLast >= 2) {
      var grpVals = grpSheet.getRange(2, 1, grpLast - 1, 4).getDisplayValues();
      for (var g = 0; g < grpVals.length; g++) {
        var rowNumG = 2 + g;
        var gIdx = Number(grpVals[g][0]) || (g + 1);
        var gName = String(grpVals[g][1] || '').trim();
        var gLeader = String(grpVals[g][2] || '').trim();
        var gFull = String(grpVals[g][3] || '').trim();
        if (!gName && !gLeader) continue;
        result.smallGroups.push({
          row: rowNumG,
          index: gIdx,
          name: gName,
          leader: gLeader,
          fullName: gFull || (gIdx + '. ' + gName),
        });
        groupNameByIndex[String(gIdx)] = gFull || gName;
      }
    }
  }

  // 2. Read DANH SÁCH CHÍNH (A7:M{lastRow}, max row 500) via getDisplayValues() for main-sheet enrichment + Row 2 week map
  var mainByCode = {};
  var mainSheet = ss.getSheetByName('DANH SÁCH CHÍNH');
  if (mainSheet) {
    var idCol = detectMainIdColumn_(mainSheet);
    result.mainIdColLetter = colToLetter_(idCol);
    var mainLast = Math.min(500, mainSheet.getLastRow());
    if (mainLast >= 7) {
      var width = Math.max(13, idCol);
      var mainVals = mainSheet.getRange(7, 1, mainLast - 6, width).getDisplayValues();
      for (var m = 0; m < mainVals.length; m++) {
        var rowNumM = 7 + m; // Exact row on sheet (starts strictly at row 7)
        var mCode = String(mainVals[m][idCol - 1] || '').trim();
        var mName = String(mainVals[m][4] || '').trim(); // Col E = Họ & Tên (đầy đủ)
        if (!mCode && !mName) continue;
        if (!mName) continue; // Skip pre-allocated blank-name template rows

        var rawGroupColB = String(mainVals[m][1] || '').trim();
        var rawGroupIdxColD = String(mainVals[m][3] || '').trim();
        var mappedGroupMain = rawGroupColB;
        if (!mappedGroupMain && rawGroupIdxColD && groupNameByIndex[rawGroupIdxColD]) {
          mappedGroupMain = groupNameByIndex[rawGroupIdxColD];
        } else if (!mappedGroupMain && /^\d+$/.test(rawGroupIdxColD)) {
          mappedGroupMain = 'Tổ ' + rawGroupIdxColD;
        }
        if (mappedGroupMain.toLowerCase() === 'chưa') {
          mappedGroupMain = '';
        }

        if (mCode) {
          mainByCode[normalizeCode_(mCode)] = {
            mainSheetRow: rowNumM,
            familyCode: String(mainVals[m][0] || '').trim(),
            smallGroupName: mappedGroupMain,
            homeCareStatus: String(mainVals[m][2] || '').trim(),
            smallGroupIndex: rawGroupIdxColD,
            ageGroup: String(mainVals[m][9] || '').trim(),
            baptismYear: String(mainVals[m][10] || '').trim(),
            note: String(mainVals[m][11] || '').trim(),
          };
        }
      }
    }
    result.weekColumns = readWeekColumnMap_(mainSheet);
  }

  // 3. Master source: TẠO MÃ ĐỊNH DANH (A7:P{lastRow}, max row 520) via getDisplayValues(), deduplicated by maDinhDanh
  var seenCodes = {};
  var duplicatesSkipped = 0;
  var idSheet = ss.getSheetByName('TẠO MÃ ĐỊNH DANH');
  if (idSheet) {
    var idLast = Math.min(520, idSheet.getLastRow());
    if (idLast >= 7) {
      var idWidth = Math.min(16, Math.max(9, idSheet.getLastColumn()));
      var idVals = idSheet.getRange(7, 1, idLast - 6, idWidth).getDisplayValues();
      for (var i = 0; i < idVals.length; i++) {
        var rowNumId = 7 + i; // Exact row on sheet (blank rows not removed before index)
        var code = String(idVals[i][0] || '').trim();
        var name = String(idVals[i][1] || '').trim();
        if (!code && !name) continue;
        if (!name) continue; // Skip pre-allocated empty template rows

        var normCode = normalizeCode_(code);
        if (normCode) {
          if (seenCodes[normCode]) {
            duplicatesSkipped++;
            continue; // Strict deduplication by maDinhDanh
          }
          seenCodes[normCode] = true;
        }

        var mainInfo = normCode ? mainByCode[normCode] : null;
        var colNGroup = idWidth >= 14 ? String(idVals[i][13] || '').trim() : '';
        var resolvedGroup = colNGroup || (mainInfo && mainInfo.smallGroupName) || 'Chưa phân tổ';
        if (resolvedGroup.toLowerCase() === 'chưa') resolvedGroup = 'Chưa phân tổ';

        var rawStudent = idWidth >= 12 ? String(idVals[i][11] || '').trim().toUpperCase() : '';
        var isStudent = rawStudent === 'TRUE' || rawStudent === '1' || rawStudent === 'X' || rawStudent === 'CÓ';
        var colMBaptism = idWidth >= 13 ? String(idVals[i][12] || '').trim() : '';
        var colOFamily = idWidth >= 15 ? String(idVals[i][14] || '').trim() : '';
        var statusStr = String(idVals[i][6] || '').trim() || (mainInfo ? 'Đang ở DS chính' : 'Đang ở DS chính');

        var rec = {
          row: mainInfo ? mainInfo.mainSheetRow : rowNumId,
          sheetRow: mainInfo ? mainInfo.mainSheetRow : rowNumId,
          idSheetRow: rowNumId,
          maDinhDanh: code,
          memberCode: code,
          hoTen: name,
          fullName: name,
          toNho: resolvedGroup,
          smallGroupName: resolvedGroup,
          smallGroupIndex: mainInfo ? mainInfo.smallGroupIndex : '',
          familyCode: colOFamily || (mainInfo ? mainInfo.familyCode : ''),
          homeCareStatus: mainInfo ? mainInfo.homeCareStatus : '',
          gender: String(idVals[i][2] || '').trim(),
          birthYear: String(idVals[i][3] || '').trim(),
          status: statusStr,
          address: String(idVals[i][7] || '').trim(),
          phone: String(idVals[i][8] || '').trim(),
          note: String(idVals[i][9] || (mainInfo ? mainInfo.note : '') || '').trim(),
          isStudent: isStudent,
          baptismYear: colMBaptism || (mainInfo ? mainInfo.baptismYear : ''),
          ageGroup: mainInfo ? mainInfo.ageGroup : '',
        };

        result.idDirectory.push(rec);
        result.members.push(rec);
      }
    }
  }

  result.sourceTab = 'TẠO MÃ ĐỊNH DANH';
  result.duplicatesSkipped = duplicatesSkipped;
  result.totalCount = result.members.length;
  return result;
}

function doGet(e) {
  try {
    var params = (e && e.parameter) ? e.parameter : {};
    if (params.secret && String(params.secret).trim() !== getConfiguredSecret_()) {
      return jsonResponse_({ ok: false, error: 'Sai mã SYNC_SECRET.' });
    }
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var snap = buildLightweightSnapshot_(ss);
    if (params.action === 'pullMembers') {
      snap.action = 'pullMembers';
    }
    return jsonResponse_(snap);
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: err && err.message ? err.message : String(err),
    });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonResponse_({ ok: false, error: 'Empty request body' });
    }

    var body = JSON.parse(e.postData.contents);
    var expectedSecret = getConfiguredSecret_();
    if (!body.secret || String(body.secret).trim() !== expectedSecret) {
      return jsonResponse_({ ok: false, error: 'Sai mã SYNC_SECRET. Vui lòng kiểm tra lại.' });
    }

    var action = body.action || 'ping';
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var nowStr = new Date().toISOString();

    if (action === 'ping') {
      var foundTabs = [];
      ['TẠO MÃ ĐỊNH DANH', 'ĐẶT TÊN TỔ NHỎ', 'DANH SÁCH CHÍNH'].forEach(function (t) {
        if (ss.getSheetByName(t)) foundTabs.push(t);
      });
      return jsonResponse_({
        ok: true,
        action: 'ping',
        spreadsheetName: ss.getName(),
        foundTabs: foundTabs,
        message: 'Kết nối OK tới "' + ss.getName() + '" (' + foundTabs.length + '/3 tab mở khóa sẵn sàng).',
        updatedAt: nowStr,
      });
    }

    if (action === 'getData' || action === 'pullMembers') {
      var snap = buildLightweightSnapshot_(ss);
      snap.action = action;
      return jsonResponse_(snap);
    }

    if (action === 'upsertCells') {
      var upsertRes = handleUpsertCells_(ss, body);
      return jsonResponse_({
        ok: true,
        action: 'upsertCells',
        spreadsheetName: ss.getName(),
        counts: {
          cellsWritten: upsertRes.written,
        },
        updatedRanges: upsertRes.updatedRanges,
        skippedFormulas: upsertRes.skippedFormulas,
        skippedProtected: upsertRes.skippedProtected,
        warnings: upsertRes.warnings,
        message:
          'Đã ghi ' + upsertRes.written + ' ô lên Sheet' +
          (upsertRes.skippedFormulas > 0 ? ' · Đã né ' + upsertRes.skippedFormulas + ' ô công thức' : '') +
          (upsertRes.skippedProtected.length > 0 ? ' · Bỏ qua ' + upsertRes.skippedProtected.length + ' ô khóa' : '') +
          '.',
        updatedAt: nowStr,
      });
    }

    if (action === 'syncWeek') {
      var weekRes = handleSyncWeek_(ss, body);
      return jsonResponse_({
        ok: weekRes.weekStartCol >= MIN_MAIN_WEEK_COL_,
        action: 'syncWeek',
        spreadsheetName: ss.getName(),
        weekStartCol: weekRes.weekStartCol,
        weekColLetter: weekRes.weekColLetter,
        counts: {
          mainUpdated: weekRes.matchedMembers,
          cellsWritten: weekRes.writtenCells,
        },
        updatedRanges: weekRes.updatedRanges,
        skippedFormulas: weekRes.skippedFormulas,
        skippedProtected: weekRes.skippedProtected,
        warnings: weekRes.warnings,
        error: weekRes.weekStartCol < MIN_MAIN_WEEK_COL_
          ? (weekRes.warnings[0] || 'Không tìm thấy cột tuần đang chọn trên DANH SÁCH CHÍNH.')
          : undefined,
        message:
          weekRes.weekStartCol >= MIN_MAIN_WEEK_COL_
            ? ('Đồng bộ tuần hoàn tất (từ cột ' + weekRes.weekColLetter + '): ' +
              weekRes.matchedMembers + ' thành viên · ' +
              weekRes.updatedRanges.length + ' cột cập nhật' +
              (weekRes.skippedFormulas > 0 ? ' · Đã né ' + weekRes.skippedFormulas + ' ô công thức' : '') +
              (weekRes.skippedProtected.length > 0 ? ' · Bỏ qua ' + weekRes.skippedProtected.length + ' cột khóa' : '') +
              '.')
            : undefined,
        updatedAt: nowStr,
      });
    }

    return jsonResponse_({
      ok: false,
      error: 'Action không hỗ trợ: ' + action + '. Chỉ hỗ trợ: ping, getData, upsertCells, syncWeek.',
    });
  } catch (err) {
    return jsonResponse_({
      ok: false,
      error: err && err.message ? err.message : String(err),
    });
  } finally {
    lock.releaseLock();
  }
}
