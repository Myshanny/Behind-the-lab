/**
 * Behind the Brand – nhận dữ liệu người chơi và ghi vào Google Sheet.
 * Mỗi lượt chơi = 1 dòng (cập nhật theo session_code), tự thêm cột mới khi cần.
 *
 * CÁCH CÀI (làm 1 lần):
 * 1. Mở Google Sheet → Tiện ích mở rộng (Extensions) → Apps Script.
 * 2. Xoá code mẫu, dán toàn bộ file này vào, bấm Lưu.
 * 3. Triển khai (Deploy) → Tùy chọn triển khai mới (New deployment) → loại "Ứng dụng web" (Web app)
 *      - Thực thi với tư cách (Execute as): Tôi (Me)
 *      - Người có quyền truy cập (Who has access): Bất kỳ ai (Anyone)
 * 4. Cấp quyền khi được hỏi, rồi sao chép "URL ứng dụng web" (kết thúc bằng /exec).
 * 5. Dán URL đó vào DATA_WEBHOOK_URL ở đầu file index.html.
 */
var SHEET_ID = '1mup4A-_D2-RPRGLxyTmedBCopwbdaq_fpot1iXEeSiQ';
var SHEET_NAME = 'Players';

// Thứ tự cột ưu tiên; các trường khác sẽ được thêm vào cuối.
var PREFERRED = [
  'session_code', 'status', 'player_name', 'player_type', 'knowledge_level', 'player_consent', 'consent_at',
  'started_at', 'completed_at', 'duration_seconds', 'sent_at', 'result_code', 'prototype_version',
  'pre_score', 'post_score', 'score_change', 'score_change_percent', 'score_max',
  'm1_score', 'm2_score', 'm3_score', 'm4_score', 'm5_score', 'total_score',
  'm1_picks', 'm1_core_clues', 'm1_pick_score', 'm1_insight_choice', 'm1_insight_text', 'm1_insight_score', 'm1_completed_at',
  'm2_checklist', 'm2_route', 'm2_reason', 'm2_checklist_score', 'm2_route_score', 'm2_completed_at',
  'm3_budget_sampling', 'm3_budget_tiktok', 'm3_budget_meta', 'm3_budget_youtube', 'm3_order', 'm3_kpis',
  'm3_budget_score', 'm3_kpi_score', 'm3_completed_at',
  'm4_placement', 'm4_correct', 'm4_completed_at',
  'm5_plan', 'm5_selected', 'm5_completed_at',
  'reflection_perception_change', 'reflection_action_30_days', 'improvement_suggestion', 'likert_average'
];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var rec = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);

    // Tiêu đề cột
    var lastCol = sh.getLastColumn();
    var headers = lastCol ? sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String) : [];
    var keys = PREFERRED.filter(function (k) { return k in rec; })
      .concat(Object.keys(rec).filter(function (k) { return PREFERRED.indexOf(k) < 0; }));
    var missing = keys.filter(function (k) { return headers.indexOf(k) < 0; });
    if (missing.length) {
      sh.getRange(1, headers.length + 1, 1, missing.length).setValues([missing]);
      headers = headers.concat(missing);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    }

    var row = headers.map(function (h) {
      var v = rec[h];
      return v === null || v === undefined ? '' : (typeof v === 'object' ? JSON.stringify(v) : v);
    });

    // Tìm dòng cũ theo session_code để cập nhật
    var codeCol = headers.indexOf('session_code') + 1;
    var target = 0;
    if (rec.session_code && sh.getLastRow() > 1) {
      var codes = sh.getRange(2, codeCol, sh.getLastRow() - 1, 1).getValues();
      for (var i = 0; i < codes.length; i++) {
        if (String(codes[i][0]) === String(rec.session_code)) { target = i + 2; break; }
      }
    }
    if (target) sh.getRange(target, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);

    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput('Behind the Brand webhook OK');
}
