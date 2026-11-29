/**
 * Brity 메신저 활용 사례 공유 — 백엔드 (Google Apps Script 웹앱)
 * 프론트엔드: https://gone.cap89.com/cases/
 *
 * 1) script.google.com 에서 새 프로젝트 → 이 코드 붙여넣기 → 저장
 * 2) setup 함수 실행 (권한 허용) → 'Brity 활용 사례 DB' 스프레드시트가 만들어집니다
 * 3) 배포 → 새 배포 → 웹 앱 (실행: 나 / 액세스: 모든 사용자)
 * 4) 받은 /exec 주소를 cases/index.html 의 API_URL 에 넣습니다
 *
 * 숨기고 싶은 사례는 시트의 visible 열을 FALSE 로 바꾸면 사이트에서 사라집니다.
 */

var SHEET = 'cases';
var HEAD = ['id', 'createdAt', 'category', 'level', 'school', 'author', 'title', 'situation', 'how', 'effect', 'tags', 'likes', 'visible'];
var CATS = ['notice', 'collab', 'talk', 'file', 'etc'];
var LEVELS = ['초등', '중학교', '고등학교', '특수', '기관', '기타'];

function setup() {
  var ss = getSS_();
  var sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEAD);
    sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#e8eefc');
    sh.setFrozenRows(1);
    var now = new Date();
    var seed = [
      ['notice', '초등', '예시 사례', '교무부', '전 교직원 공지는 워크스페이스 공지로 한 번에', '회의 일정·제출 기한 안내가 메신저 쪽지, 단톡, 구두로 흩어져 놓치는 선생님이 많았습니다.', '교무부가 [교직원 공지] 워크스페이스에 📌 말머리 형식(무엇·언제·어디서·할 일)으로 올리고, 확인한 선생님은 ✅ 반응을 남깁니다.', '누가 확인했는지 한눈에 보이고, 같은 질문이 줄었습니다.', '공지,워크스페이스,반응', 3],
      ['file', '초등', '예시 사례', '6학년 부장', '학년 평가계획은 드라이브 한 파일로 함께 작성', '반마다 파일을 따로 만들어 보내다 보니 최종본이 무엇인지 헷갈렸습니다.', '학년 워크스페이스 드라이브에 평가계획 원본 하나를 올리고, 각 반 담임이 같은 파일의 자기 반 칸만 수정합니다. 파일명은 [학년]_[문서명]_[날짜] 규칙을 지킵니다.', '수합·취합 시간이 크게 줄고 최신본 논란이 사라졌습니다.', '드라이브,협업문서,파일명규칙', 2],
      ['talk', '중학교', '예시 사례', '정보부', '개별 문의는 담당자 1:1 대화방으로', '전체방에 개인 문의가 올라오면 공지가 묻혔습니다.', '업무 담당자를 대화방 상단에 고정해 두고, 개인 문의는 1:1 대화로 보내기로 약속했습니다. 답변이 필요한 공통 질문만 담당자가 FAQ로 정리해 공지합니다.', '공지 채널이 깔끔해지고 문의 응답도 빨라졌습니다.', '대화방,1:1문의,약속', 1]
    ];
    seed.forEach(function (r, i) {
      sh.appendRow(['ex' + (i + 1), new Date(now.getTime() - (3 - i) * 86400000)].concat(r).concat([true]));
    });
    sh.autoResizeColumns(1, HEAD.length);
  }
  Logger.log('스프레드시트: ' + ss.getUrl());
}

function getSS_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SHEET_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  var active = null;
  try { active = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) {}
  var ss = active || SpreadsheetApp.create('Brity 활용 사례 DB');
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}

function sheet_() {
  var sh = getSS_().getSheetByName(SHEET);
  if (!sh) { setup(); sh = getSS_().getSheetByName(SHEET); }
  return sh;
}

function out_(obj, cb) {
  var s = JSON.stringify(obj);
  if (cb && /^[\w.$]+$/.test(cb)) {
    return ContentService.createTextOutput(cb + '(' + s + ')').setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  try {
    if (p.action === 'ping') return out_({ ok: true, time: new Date().toISOString() }, p.callback);
    return out_({ ok: true, cases: list_() }, p.callback);
  } catch (err) {
    return out_({ ok: false, error: String(err) }, p.callback);
  }
}

function doPost(e) {
  var body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (err) { return out_({ ok: false, error: '잘못된 요청입니다' }); }
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    if (body.action === 'add') return out_(add_(body));
    if (body.action === 'like') return out_(like_(body));
    return out_({ ok: false, error: '알 수 없는 요청입니다' });
  } catch (err) {
    return out_({ ok: false, error: String(err.message || err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function list_() {
  var sh = sheet_();
  var v = sh.getDataRange().getValues();
  var h = v.shift();
  var idx = {}; h.forEach(function (k, i) { idx[k] = i; });
  return v.filter(function (r) {
    return r[idx.id] !== '' && String(r[idx.visible]).toUpperCase() !== 'FALSE';
  }).map(function (r) {
    var o = {};
    HEAD.forEach(function (k) { if (k !== 'visible') o[k] = r[idx[k]]; });
    o.createdAt = r[idx.createdAt] instanceof Date ? r[idx.createdAt].toISOString() : String(r[idx.createdAt]);
    o.likes = Number(r[idx.likes]) || 0;
    return o;
  }).reverse();
}

function clean_(s, max) {
  s = String(s == null ? '' : s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').trim();
  if (/^[=+\-@]/.test(s)) s = "'" + s; // 시트 수식 주입 방지
  return s.slice(0, max);
}

function add_(b) {
  if (b.website) return { ok: true }; // 스팸 봇용 빈 칸
  var title = clean_(b.title, 60), how = clean_(b.how, 800);
  if (title.length < 4) return { ok: false, error: '제목을 4자 이상 적어 주세요' };
  if (how.length < 10) return { ok: false, error: '활용 방법을 10자 이상 적어 주세요' };
  var cat = CATS.indexOf(b.category) >= 0 ? b.category : 'etc';
  var lv = LEVELS.indexOf(b.level) >= 0 ? b.level : '기타';
  var id = 'c' + Utilities.getUuid().slice(0, 8);
  var row = [id, new Date(), cat, lv, clean_(b.school, 30) || '익명 학교', clean_(b.author, 20) || '익명',
    title, clean_(b.situation, 500), how, clean_(b.effect, 400), clean_(b.tags, 80), 0, true];
  sheet_().appendRow(row);
  return { ok: true, id: id };
}

function like_(b) {
  var sh = sheet_();
  var ids = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues();
  var col = HEAD.indexOf('likes') + 1;
  for (var i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(b.id)) {
      var cell = sh.getRange(i + 2, col);
      var n = Math.max(0, (Number(cell.getValue()) || 0) + (b.delta < 0 ? -1 : 1));
      cell.setValue(n);
      return { ok: true, likes: n };
    }
  }
  return { ok: false, error: '사례를 찾지 못했어요' };
}
