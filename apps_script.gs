/**
 * 리퀴드 글래스 가독성 실험 — 결과 수신용 Apps Script
 *
 * 구글 시트 → 확장 프로그램 → Apps Script 에 이 코드를 통째로 붙여넣고
 * 웹 앱으로 배포(실행: 나, 액세스: 모든 사용자)하세요. 자세한 방법은 README.md.
 *
 * - trials / ratings / participants 탭이 없으면 자동으로 만들고 첫 줄에 열 이름을 넣습니다.
 * - trials 는 participant_id + trial_index, ratings 는 participant_id + condition_id 가 같으면 건너뜁니다(중복 방지).
 * - participants 는 participant_id 기준으로 한 줄을 계속 덮어씁니다(중간 전송 → 최종 전송).
 */

var HEADERS = {
  trials: ['participant_id', 'trial_index', 'practice', 'condition_id', 'main_condition', 'opacity', 'refraction', 'background', 'bg_image',
    'target', 'target_row', 'target_col', 'tapped', 'correct', 'cant_see', 'timeout', 'interrupted', 'rt_ms', 'layout', 'timestamp', 'test'],
  ratings: ['participant_id', 'condition_id', 'main_condition', 'opacity', 'refraction', 'background', 'legibility', 'aesthetics', 'test'],
  participants: ['participant_id', 'start_time', 'end_time', 'total_duration_s', 'phone_type', 'lg_experience', 'vision_corrected', 'vision_normal', 'location',
    'env_brightness', 'env_nightshift', 'env_quiet_posture', 'env_dnd', 'screen_w', 'screen_h', 'dpr', 'user_agent', 'in_app_browser',
    'eye_fatigue', 'distracted', 'completed', 'test', 'last_update', 'mode']
};

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var data = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var added = { trials: 0, ratings: 0 };
    if (data.trials && data.trials.length) {
      added.trials = appendUnique_(ss, 'trials', data.trials, ['participant_id', 'trial_index']);
    }
    if (data.ratings && data.ratings.length) {
      added.ratings = appendUnique_(ss, 'ratings', data.ratings, ['participant_id', 'condition_id']);
    }
    if (data.participant && data.participant.participant_id) {
      var p = data.participant;
      p.last_update = new Date().toISOString();
      upsert_(ss, 'participants', p, 'participant_id');
    }
    return json_({ ok: true, added: added });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return json_({ ok: true, message: 'liquid glass experiment endpoint is alive' });
}

/** 처음 한 번 실행하면 세 탭을 미리 만들어 둡니다(선택). */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(HEADERS).forEach(function (name) { sheet_(ss, name); });
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_(ss, name) {
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]);
    sh.setFrozenRows(1);
  } else if (sh.getLastColumn() < HEADERS[name].length) {
    // 나중에 열이 추가된 경우(예: mode) 첫 줄 열 이름을 새 목록으로 맞춤
    sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]);
  }
  return sh;
}

// 수식으로 해석될 수 있는 문자열(=, +, -, @ 로 시작)은 앞에 ' 를 붙여 글자로 저장
function cell_(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'string' && /^[=+\-@]/.test(v)) return "'" + v;
  return v;
}

function appendUnique_(ss, name, rows, keyCols) {
  var sh = sheet_(ss, name), head = HEADERS[name];
  var ki = keyCols.map(function (k) { return head.indexOf(k); });
  var seen = {}, last = sh.getLastRow();
  if (last > 1) {
    var vals = sh.getRange(2, 1, last - 1, head.length).getValues();
    vals.forEach(function (r) { seen[ki.map(function (i) { return String(r[i]); }).join('|')] = 1; });
  }
  var out = [];
  rows.forEach(function (r) {
    var key = keyCols.map(function (k) { return String(r[k]); }).join('|');
    if (seen[key]) return;
    seen[key] = 1;
    out.push(head.map(function (h) { return cell_(r[h]); }));
  });
  if (out.length) sh.getRange(sh.getLastRow() + 1, 1, out.length, head.length).setValues(out);
  return out.length;
}

function upsert_(ss, name, obj, keyCol) {
  var sh = sheet_(ss, name), head = HEADERS[name], ki = head.indexOf(keyCol);
  var row = head.map(function (h) { return cell_(obj[h]); });
  var last = sh.getLastRow();
  if (last > 1) {
    var keys = sh.getRange(2, ki + 1, last - 1, 1).getValues();
    for (var i = 0; i < keys.length; i++) {
      if (String(keys[i][0]) === String(obj[keyCol])) {
        sh.getRange(i + 2, 1, 1, head.length).setValues([row]);
        return;
      }
    }
  }
  sh.getRange(last + 1, 1, 1, head.length).setValues([row]);
}
