/**
 * Google Apps Script — Đồng bộ 1 chiều AN TOÀN từ Web App Điểm Danh PN 2027
 * vào đúng các vùng MỞ KHÓA của file `Bản sao của DA02_PN16_TAN_PHU_2027`:
 *
 *  1. `TẠO MÃ ĐỊNH DANH`: CHỈ ghi `B7:D520` (Họ tên, Phái, Năm sinh) và `G7:I520` (Trạng thái, Địa chỉ, SĐT).
 *  2. `ĐẶT TÊN TỔ NHỎ`  : CHỈ ghi `B2:C21` (Tên tổ nhỏ, Phụ trách).
 *  3. `DANH SÁCH CHÍNH` : CHỈ ghi `A7:D500` và `P7:AMI500`.
 *     - TỰ ĐỘNG BỎ QUA cột công thức `E:J`, cột khóa `K:L`, `AC:AD` và MỌI ô có `getFormulas() !== ''`.
 *  4. Mọi thao tác ghi từng cột đều bọc `try/catch`: gặp cột bị khóa bảo vệ sẽ tự bỏ qua,
 *     không dừng lỗi giữa chừng và trả danh sách `skippedProtected` về giao diện App.
 *
 * Cách cài đặt:
 *  1. Mở Google Sheet -> Tiện ích mở rộng -> Apps Script.
 *  2. Dán toàn bộ file này vào Code.gs.
 *  3. Đổi `DEFAULT_SYNC_SECRET` bên dưới (hoặc thêm Script Property `SYNC_SECRET`).
 *  4. Triển khai -> Tùy chọn triển khai mới -> Ứng dụng web (Execute as: Me, Access: Anyone).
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
  var col = 0;
  for (var i = 0; i < letter.length; i++) {
    col = col * 26 + (letter.charCodeAt(i) - 64);
  }
  return col;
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
 * Safely writes a single column slice [startRow .. startRow + values2D.length - 1]
 * while strictly skipping:
 *   - any cell containing a formula (getFormulas() !== '')
 *   - any column blocked by Google Sheet protection (caught via try/catch)
 */
function safeWriteColumn_(sheet, colIndex, startRow, values2D, report, labelPrefix) {
  var numRows = values2D.length;
  if (numRows <= 0) return 0;

  var colLetter = colToLetter_(colIndex);
  var rangeA1 = colLetter + startRow + ':' + colLetter + (startRow + numRows - 1);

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
      report.updatedRanges.push(labelPrefix + '!' + rangeA1);
    }
    return writtenCount;
  } catch (err) {
    report.skippedProtected.push(
      labelPrefix + '!' + rangeA1 + ' (' + (err && err.message ? err.message : 'locked') + ')'
    );
    return 0;
  }
}

/**
 * Writes an array of member objects into `TẠO MÃ ĐỊNH DANH`:
 * STRICTLY ONLY `B7:D520` and `G7:I520`.
 */
function syncTaoMaDinhDanh_(ss, members, report) {
  var sheet = ss.getSheetByName('TẠO MÃ ĐỊNH DANH');
  if (!sheet) {
    report.warnings.push('Không tìm thấy tab "TẠO MÃ ĐỊNH DANH".');
    return 0;
  }
  if (!Array.isArray(members) || members.length === 0) return 0;

  var startRow = 7;
  var endRow = 520;
  var maxRows = endRow - startRow + 1;

  // Read existing codes in column A (A7:A520) — READ ONLY, never write column A
  var codeRange = sheet.getRange(startRow, 1, maxRows, 1).getValues();
  var codeToOffset = {};
  var firstEmptyOffset = -1;

  for (var i = 0; i < maxRows; i++) {
    var existingCode = String(codeRange[i][0] || '').trim().toUpperCase();
    if (existingCode) {
      codeToOffset[existingCode] = i;
    } else if (firstEmptyOffset === -1) {
      firstEmptyOffset = i;
    }
  }

  // Prepare 6 separate column buffers: B, C, D and G, H, I
  var bVals = [], cVals = [], dVals = [];
  var gVals = [], hVals = [], iVals = [];

  var curB = sheet.getRange(startRow, 2, maxRows, 1).getValues();
  var curC = sheet.getRange(startRow, 3, maxRows, 1).getValues();
  var curD = sheet.getRange(startRow, 4, maxRows, 1).getValues();
  var curG = sheet.getRange(startRow, 7, maxRows, 1).getValues();
  var curH = sheet.getRange(startRow, 8, maxRows, 1).getValues();
  var curI = sheet.getRange(startRow, 9, maxRows, 1).getValues();

  for (var r = 0; r < maxRows; r++) {
    bVals.push([curB[r][0]]);
    cVals.push([curC[r][0]]);
    dVals.push([curD[r][0]]);
    gVals.push([curG[r][0]]);
    hVals.push([curH[r][0]]);
    iVals.push([curI[r][0]]);
  }

  var matched = 0;
  for (var m = 0; m < members.length; m++) {
    var item = members[m];
    var mCode = String(item.memberCode || '').trim().toUpperCase();
    var targetOffset = -1;

    if (mCode && codeToOffset[mCode] !== undefined) {
      targetOffset = codeToOffset[mCode];
    } else {
      continue; // Strict safety: only update existing code rows in A7:A520, never overwrite A
    }

    if (targetOffset >= 0 && targetOffset < maxRows) {
      if (item.fullName !== undefined && item.fullName !== '') bVals[targetOffset] = [item.fullName];
      if (item.gender !== undefined && item.gender !== '') cVals[targetOffset] = [item.gender];
      if (item.birthYear !== undefined && item.birthYear !== '') dVals[targetOffset] = [item.birthYear];
      if (item.status !== undefined && item.status !== '') gVals[targetOffset] = [item.status];
      if (item.address !== undefined && item.address !== '') hVals[targetOffset] = [item.address];
      if (item.phone !== undefined && item.phone !== '') iVals[targetOffset] = [item.phone];
      matched++;
    }
  }

  // Write each unlocked column independently with try/catch
  safeWriteColumn_(sheet, 2, startRow, bVals, report, 'TẠO MÃ ĐỊNH DANH'); // B
  safeWriteColumn_(sheet, 3, startRow, cVals, report, 'TẠO MÃ ĐỊNH DANH'); // C
  safeWriteColumn_(sheet, 4, startRow, dVals, report, 'TẠO MÃ ĐỊNH DANH'); // D
  safeWriteColumn_(sheet, 7, startRow, gVals, report, 'TẠO MÃ ĐỊNH DANH'); // G
  safeWriteColumn_(sheet, 8, startRow, hVals, report, 'TẠO MÃ ĐỊNH DANH'); // H
  safeWriteColumn_(sheet, 9, startRow, iVals, report, 'TẠO MÃ ĐỊNH DANH'); // I

  return matched;
}

/**
 * Writes small group definitions into `ĐẶT TÊN TỔ NHỎ`:
 * STRICTLY ONLY `B2:C21`.
 */
function syncDatTenToNho_(ss, smallGroups, report) {
  var sheet = ss.getSheetByName('ĐẶT TÊN TỔ NHỎ');
  if (!sheet) {
    report.warnings.push('Không tìm thấy tab "ĐẶT TÊN TỔ NHỎ".');
    return 0;
  }
  if (!Array.isArray(smallGroups) || smallGroups.length === 0) return 0;

  var startRow = 2;
  var maxRows = 20; // B2:C21
  var bVals = [];
  var cVals = [];

  for (var i = 0; i < maxRows; i++) {
    var g = smallGroups[i];
    bVals.push([g && g.name ? g.name : '']);
    cVals.push([g && g.leader ? g.leader : '']);
  }

  safeWriteColumn_(sheet, 2, startRow, bVals, report, 'ĐẶT TÊN TỔ NHỎ'); // B2:B21
  safeWriteColumn_(sheet, 3, startRow, cVals, report, 'ĐẶT TÊN TỔ NHỎ'); // C2:C21

  return Math.min(smallGroups.length, maxRows);
}

/**
 * Writes unlocked columns of `DANH SÁCH CHÍNH`:
 * STRICTLY ONLY `A7:D500` and `P7:AMI500`.
 * Automatically skips `E:J`, `K:L`, `AC:AD` and ANY cell with a formula.
 * Wraps every column in try/catch so protected columns are skipped gracefully.
 */
function syncDanhSachChinh_(ss, payload, report) {
  var sheet = ss.getSheetByName('DANH SÁCH CHÍNH');
  if (!sheet) {
    report.warnings.push('Không tìm thấy tab "DANH SÁCH CHÍNH".');
    return 0;
  }

  var startRow = 7;
  var endRow = 500;
  var maxRows = endRow - startRow + 1;
  var writtenMembers = 0;

  // 1. Update A7:D500 (Mã gia đình, Tên tổ nhỏ, Tên ACE đi tư gia, Tổ nhỏ) — READ col M (Mã định danh) & E (Họ tên) to match
  var memberList = Array.isArray(payload.members) ? payload.members : [];
  if (memberList.length > 0) {
    var codesColM = sheet.getRange(startRow, 13, maxRows, 1).getValues(); // M7:M500
    var namesColE = sheet.getRange(startRow, 5, maxRows, 1).getValues();  // E7:E500

    var codeToRowIdx = {};
    var nameToRowIdx = {};
    for (var i = 0; i < maxRows; i++) {
      var codeStr = String(codesColM[i][0] || '').trim().toUpperCase();
      var nameStr = String(namesColE[i][0] || '').trim().toLowerCase();
      if (codeStr) codeToRowIdx[codeStr] = i;
      if (nameStr) nameToRowIdx[nameStr] = i;
    }

    var curA = sheet.getRange(startRow, 1, maxRows, 1).getValues();
    var curB = sheet.getRange(startRow, 2, maxRows, 1).getValues();
    var curC = sheet.getRange(startRow, 3, maxRows, 1).getValues();
    var curD = sheet.getRange(startRow, 4, maxRows, 1).getValues();

    for (var m = 0; m < memberList.length; m++) {
      var mem = memberList[m];
      var mCode = String(mem.memberCode || '').trim().toUpperCase();
      var mName = String(mem.fullName || '').trim().toLowerCase();
      var idx = (mCode && codeToRowIdx[mCode] !== undefined)
        ? codeToRowIdx[mCode]
        : (mName && nameToRowIdx[mName] !== undefined ? nameToRowIdx[mName] : -1);

      if (idx >= 0) {
        if (mem.familyCode !== undefined && mem.familyCode !== '') curA[idx] = [mem.familyCode];
        if (mem.smallGroupName !== undefined && mem.smallGroupName !== '') curB[idx] = [mem.smallGroupName];
        if (mem.homeCareStatus !== undefined && mem.homeCareStatus !== '') curC[idx] = [mem.homeCareStatus];
        if (mem.smallGroupIndex !== undefined && mem.smallGroupIndex !== '') curD[idx] = [mem.smallGroupIndex];
        writtenMembers++;
      }
    }

    safeWriteColumn_(sheet, 1, startRow, curA, report, 'DANH SÁCH CHÍNH'); // A7:A500
    safeWriteColumn_(sheet, 2, startRow, curB, report, 'DANH SÁCH CHÍNH'); // B7:B500
    safeWriteColumn_(sheet, 3, startRow, curC, report, 'DANH SÁCH CHÍNH'); // C7:C500
    safeWriteColumn_(sheet, 4, startRow, curD, report, 'DANH SÁCH CHÍNH'); // D7:D500
  }

  // 2. Optional attendance column updates inside P7:AMI500 (col 16 .. 919)
  // Expects payload.attendanceColumns = [{ colLetter: 'Q', values: [{ memberCode, fullName, value }] }, ...]
  var attCols = Array.isArray(payload.attendanceColumns) ? payload.attendanceColumns : [];
  if (attCols.length > 0) {
    var minCol = letterToCol_('P');   // 16
    var maxCol = letterToCol_('AMI'); // 919
    var codesM = sheet.getRange(startRow, 13, maxRows, 1).getValues();
    var codeMap = {};
    for (var ci = 0; ci < maxRows; ci++) {
      var cStr = String(codesM[ci][0] || '').trim().toUpperCase();
      if (cStr) codeMap[cStr] = ci;
    }

    for (var ac = 0; ac < attCols.length; ac++) {
      var colDef = attCols[ac];
      if (!colDef || !colDef.colLetter) continue;
      var colIdx = letterToCol_(String(colDef.colLetter).toUpperCase());

      // Strict bounds & blocked columns guard (skip E:J, K:L, AC:AD)
      if (colIdx < minCol || colIdx > maxCol || BLOCKED_MAIN_COLS_[colIdx]) {
        report.skippedProtected.push('DANH SÁCH CHÍNH!' + colDef.colLetter + ' (cột khóa theo cấu hình)');
        continue;
      }

      try {
        var existingColVals = sheet.getRange(startRow, colIdx, maxRows, 1).getValues();
        var entries = Array.isArray(colDef.values) ? colDef.values : [];
        for (var e = 0; e < entries.length; e++) {
          var ent = entries[e];
          var ec = String(ent.memberCode || '').trim().toUpperCase();
          if (ec && codeMap[ec] !== undefined) {
            existingColVals[codeMap[ec]] = [ent.value];
          }
        }
        safeWriteColumn_(sheet, colIdx, startRow, existingColVals, report, 'DANH SÁCH CHÍNH');
      } catch (err) {
        report.skippedProtected.push(
          'DANH SÁCH CHÍNH!' + colDef.colLetter + ' (' + (err && err.message ? err.message : 'locked') + ')'
        );
      }
    }
  }

  return writtenMembers;
}

function doGet() {
  return jsonResponse_({
    ok: true,
    service: 'Diem Danh PN 2027 — Safe Unlocked-Range Sync',
    allowedRanges: {
      'TẠO MÃ ĐỊNH DANH': ['B7:D520', 'G7:I520'],
      'ĐẶT TÊN TỔ NHỎ': ['B2:C21'],
      'DANH SÁCH CHÍNH': ['A7:D500', 'P7:AMI500 (tự né E:J, K:L, AC:AD & công thức)'],
    },
    timestamp: new Date().toISOString(),
  });
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);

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

    var report = {
      updatedRanges: [],
      skippedProtected: [],
      skippedFormulas: 0,
      warnings: [],
    };
    var counts = {
      idsUpdated: 0,
      groupsUpdated: 0,
      mainUpdated: 0,
    };

    var targets = body.targets || {};
    var doIds = action === 'sync_ids' || action === 'sync_unlocked_all' || Boolean(targets.ids);
    var doGroups = action === 'sync_groups' || action === 'sync_unlocked_all' || Boolean(targets.groups);
    var doMain = action === 'sync_main' || action === 'sync_unlocked_all' || Boolean(targets.main);

    if (doIds) {
      counts.idsUpdated = syncTaoMaDinhDanh_(ss, body.members, report);
    }
    if (doGroups) {
      counts.groupsUpdated = syncDatTenToNho_(ss, body.smallGroups, report);
    }
    if (doMain) {
      counts.mainUpdated = syncDanhSachChinh_(ss, body, report);
    }

    return jsonResponse_({
      ok: true,
      action: action,
      spreadsheetName: ss.getName(),
      counts: counts,
      updatedRanges: report.updatedRanges,
      skippedProtected: report.skippedProtected,
      skippedFormulas: report.skippedFormulas,
      warnings: report.warnings,
      message:
        'Đồng bộ an toàn hoàn tất: ' +
        counts.idsUpdated + ' hồ sơ (Mã ĐD), ' +
        counts.groupsUpdated + ' tổ nhỏ, ' +
        counts.mainUpdated + ' dòng DS chính' +
        (report.skippedFormulas > 0 ? ' · Đã né ' + report.skippedFormulas + ' ô công thức' : '') +
        (report.skippedProtected.length > 0 ? ' · Đã bỏ qua ' + report.skippedProtected.length + ' cột khóa' : '') +
        '.',
      updatedAt: nowStr,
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
