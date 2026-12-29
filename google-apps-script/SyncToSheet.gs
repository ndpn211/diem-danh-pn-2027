/**
 * Google Apps Script — Đồng bộ 1 chiều từ Web App Điểm Danh PN 2027 -> Google Sheet khóa cứng
 *
 * Bảo vệ tuyệt đối công thức:
 *  - Chỉ ghi dữ liệu thô vào các sheet đích an toàn (`APP_SYNC_DIEM_DANH`, `APP_SYNC_BIEN_DONG`,
 *    `APP_SYNC_SU_KIEN`, `APP_SYNC_TONG_TUAN`).
 *  - KHÔNG BAO GIỜ ghi đè lên ô có công thức (`getFormula() !== ''`).
 *  - Kiểm tra `SYNC_SECRET` trước khi cho phép ghi.
 *
 * Cách cài đặt nhanh (khoảng 2 phút):
 *  1. Mở Google Sheet của phòng nhóm -> Tiện ích mở rộng -> Apps Script.
 *  2. Dán toàn bộ nội dung file này vào Code.gs.
 *  3. Đổi giá trị `DEFAULT_SYNC_SECRET` bên dưới (hoặc thêm Script Property `SYNC_SECRET`).
 *  4. Bấm Triển khai (Deploy) -> Tùy chọn triển khai mới (New deployment) -> Ứng dụng web (Web app):
 *     - Thực thi dưới dạng (Execute as): Tôi (Me)
 *     - Ai có quyền truy cập (Who has access): Bất kỳ ai (Anyone)
 *  5. Copy URL Web App (dạng https://script.google.com/macros/s/.../exec) dán vào App -> PN16 · 2027 -> Đồng bộ Sheet.
 */

var DEFAULT_SYNC_SECRET = 'DOI_MA_BI_MAT_TAI_DAY_2027';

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

function getOrCreateSheet_(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (headers && headers.length > 0) {
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
      var headerRange = sheet.getRange(1, 1, 1, headers.length);
      headerRange.setFontWeight('bold');
      headerRange.setBackground('#1e3a8a');
      headerRange.setFontColor('#ffffff');
      sheet.setFrozenRows(1);
    }
  }
  return sheet;
}

/**
 * Safely writes a 2D array starting at (row, col), skipping any cell that contains a formula.
 */
function safeWriteRow_(sheet, rowIdx, values) {
  var range = sheet.getRange(rowIdx, 1, 1, values.length);
  var formulas = range.getFormulas()[0];
  var current = range.getValues()[0];
  var merged = [];
  for (var i = 0; i < values.length; i++) {
    merged.push(formulas[i] ? current[i] : values[i]);
  }
  range.setValues([merged]);
}

function doGet() {
  return jsonResponse_({
    ok: true,
    service: 'Diem Danh PN 2027 Sheet Sync',
    timestamp: new Date().toISOString(),
  });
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
      return jsonResponse_({ ok: false, error: 'Sai mã SYNC_SECRET. Vui lòng kiểm tra lại cấu hình.' });
    }

    var action = body.action || 'ping';
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var nowStr = new Date().toISOString();

    if (action === 'ping') {
      return jsonResponse_({
        ok: true,
        action: 'ping',
        spreadsheetName: ss.getName(),
        message: 'Kết nối thành công tới Google Sheet: ' + ss.getName(),
        updatedAt: nowStr,
      });
    }

    var counts = {
      attendanceRows: 0,
      weeklySummaries: 0,
      movements: 0,
      events: 0,
    };

    // 1. Sync member-level weekly attendance into APP_SYNC_DIEM_DANH
    if ((action === 'sync_week' || action === 'sync_all') && Array.isArray(body.rows) && body.rows.length > 0) {
      var attSheet = getOrCreateSheet_(ss, 'APP_SYNC_DIEM_DANH', [
        'KEY (WEEK|CODE)', 'MÃ PN', 'WEEK_KEY', 'MÃ ĐỊNH DANH', 'HỌ VÀ TÊN',
        'CN', 'PA', 'ĐI TG', 'ĐƯỢC TG', 'TN', 'BC', 'NTT', 'NCSS', 'CẬP NHẬT LÚC'
      ]);

      var existingLast = attSheet.getLastRow();
      var existingKeyToRow = {};
      if (existingLast > 1) {
        var keys = attSheet.getRange(2, 1, existingLast - 1, 1).getValues();
        for (var k = 0; k < keys.length; k++) {
          if (keys[k][0]) existingKeyToRow[String(keys[k][0])] = k + 2;
        }
      }

      var wsCode = (body.workspace && body.workspace.code) ? body.workspace.code : '';
      var toAppend = [];

      for (var r = 0; r < body.rows.length; r++) {
        var item = body.rows[r];
        var wk = item.weekKey || body.weekKey || '';
        var mCode = item.memberCode || '';
        var rowKey = wk + '|' + mCode;
        var rowValues = [
          rowKey,
          wsCode,
          wk,
          mCode,
          item.fullName || '',
          item.cn ? 1 : 0,
          item.pa ? 1 : 0,
          item.diTg ? 1 : 0,
          item.duocTg ? 1 : 0,
          item.tn ? 1 : 0,
          item.bc ? 1 : 0,
          item.ntt ? 1 : 0,
          item.ncss ? 1 : 0,
          nowStr,
        ];

        if (existingKeyToRow[rowKey]) {
          safeWriteRow_(attSheet, existingKeyToRow[rowKey], rowValues);
        } else {
          toAppend.push(rowValues);
        }
        counts.attendanceRows++;
      }

      if (toAppend.length > 0) {
        attSheet.getRange(attSheet.getLastRow() + 1, 1, toAppend.length, toAppend[0].length).setValues(toAppend);
      }
    }

    // 2. Sync weekly summaries into APP_SYNC_TONG_TUAN
    if ((action === 'sync_week' || action === 'sync_all') && Array.isArray(body.weeklySummaries) && body.weeklySummaries.length > 0) {
      var sumSheet = getOrCreateSheet_(ss, 'APP_SYNC_TONG_TUAN', [
        'WEEK_KEY', 'THÁNG', 'TUẦN', 'TỪ NGÀY', 'ĐẾN NGÀY',
        'CN', 'PA', 'ĐI TG', 'ĐƯỢC TG', 'TỔNG TG', 'TN', 'BC', 'NTT', 'NCSS', 'BT', 'CẬP NHẬT LÚC'
      ]);

      var sumLast = sumSheet.getLastRow();
      var sumKeyToRow = {};
      if (sumLast > 1) {
        var sKeys = sumSheet.getRange(2, 1, sumLast - 1, 1).getValues();
        for (var sk = 0; sk < sKeys.length; sk++) {
          if (sKeys[sk][0]) sumKeyToRow[String(sKeys[sk][0])] = sk + 2;
        }
      }

      var sumAppend = [];
      for (var s = 0; s < body.weeklySummaries.length; s++) {
        var ws = body.weeklySummaries[s];
        var sVals = [
          ws.weekKey || '',
          ws.month || '',
          ws.weekInMonth || '',
          ws.startIso || '',
          ws.endIso || '',
          ws.cn || 0,
          ws.pa || 0,
          ws.diTg || 0,
          ws.duocTg || 0,
          ws.tongTg || 0,
          ws.tn || 0,
          ws.bc || 0,
          ws.ntt || 0,
          ws.ncss || 0,
          ws.baptism || 0,
          nowStr,
        ];
        if (sumKeyToRow[ws.weekKey]) {
          safeWriteRow_(sumSheet, sumKeyToRow[ws.weekKey], sVals);
        } else {
          sumAppend.push(sVals);
        }
        counts.weeklySummaries++;
      }

      if (sumAppend.length > 0) {
        sumSheet.getRange(sumSheet.getLastRow() + 1, 1, sumAppend.length, sumAppend[0].length).setValues(sumAppend);
      }
    }

    // 3. Sync movements into APP_SYNC_BIEN_DONG
    if (Array.isArray(body.movements) && body.movements.length > 0) {
      var mvSheet = getOrCreateSheet_(ss, 'APP_SYNC_BIEN_DONG', [
        'MÃ SỰ KIỆN', 'MÃ ĐỊNH DANH', 'HỌ VÀ TÊN', 'NGÀY HIỆU LỰC',
        'LOẠI BIẾN ĐỘNG', 'TRẠNG THÁI', 'TỪ PN', 'ĐẾN PN', 'GHI CHÚ', 'CẬP NHẬT LÚC'
      ]);
      if (mvSheet.getLastRow() > 1) {
        mvSheet.getRange(2, 1, mvSheet.getLastRow() - 1, 10).clearContent();
      }
      var mvRows = body.movements.map(function (m) {
        return [
          m.eventCode || '', m.memberCode || '', m.memberName || '', m.effectiveDate || '',
          m.typeLabel || m.type || '', m.status || '', m.fromWorkspaceName || '',
          m.toWorkspaceName || '', m.note || '', nowStr
        ];
      });
      mvSheet.getRange(2, 1, mvRows.length, mvRows[0].length).setValues(mvRows);
      counts.movements = mvRows.length;
    }

    // 4. Sync events into APP_SYNC_SU_KIEN
    if (Array.isArray(body.events) && body.events.length > 0) {
      var evSheet = getOrCreateSheet_(ss, 'APP_SYNC_SU_KIEN', [
        'ID', 'WEEK_KEY', 'BẮT ĐẦU', 'KẾT THÚC', 'LOẠI', 'TÊN SỰ KIỆN',
        'ĐỊA ĐIỂM', 'PHỤ TRÁCH', 'ƯU TIÊN', 'TRẠNG THÁI', 'GHI CHÚ', 'CẬP NHẬT LÚC'
      ]);
      if (evSheet.getLastRow() > 1) {
        evSheet.getRange(2, 1, evSheet.getLastRow() - 1, 12).clearContent();
      }
      var evRows = body.events.map(function (ev) {
        return [
          ev.id || '', ev.weekKey || '', ev.startDate || '', ev.endDate || '',
          ev.eventType || '', ev.title || '', ev.location || '', ev.owner || '',
          ev.priority || '', ev.status || '', ev.note || '', nowStr
        ];
      });
      evSheet.getRange(2, 1, evRows.length, evRows[0].length).setValues(evRows);
      counts.events = evRows.length;
    }

    return jsonResponse_({
      ok: true,
      action: action,
      spreadsheetName: ss.getName(),
      counts: counts,
      message: 'Đồng bộ thành công (' + counts.attendanceRows + ' dòng điểm danh, ' + counts.weeklySummaries + ' tuần).',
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
