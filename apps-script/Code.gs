/**
 * 써니 보드게임 신청 서버 (Google Apps Script)
 *
 * 하는 일
 *  - 가입 신청(service=join)을 '가입신청' 시트에 쌓고 운영자에게 메일로 알립니다.
 *  - 참가 신청(service=attend)은 승인된 회원인지 확인한 뒤 '참가신청' 시트에 쌓습니다.
 *    그날 신청이 4명이 되는 순간 운영자에게 '개최 확정' 메일을 보냅니다.
 *  - GET 요청에는 앞으로 14일의 날짜별 신청 인원(전체·여·남)을 돌려줍니다. 이름과 번호는 돌려주지 않습니다.
 *
 * 회원 승인 방법
 *  - '가입신청' 시트의 마지막 열 '승인'에 O 를 적으면 그 회원이 참가 신청을 할 수 있습니다.
 *
 * 메일은 이 스크립트를 배포한 구글 계정으로 갑니다.
 */

const MIN_PEOPLE = 4;        // 이 인원이 모이면 개최
const OPEN_DAYS = 14;        // 오늘부터 며칠 앞까지 참가 신청을 받을지
const START = '19:30';       // 모임 시작 시간 (이 시간이 지나면 오늘 신청은 마감)
const TZ = 'Asia/Seoul';

const SHEET_MEMBERS = '가입신청';
const SHEET_ATTEND = '참가신청';
const MEMBER_HEADERS = ['접수 시각', '이름', '출생연도', '성별', '휴대폰', '참여 가능 요일', '보드게임 경험', '좋아하는 종류', '해 보고 싶은 게임', '알게 된 경로', '승인'];
const ATTEND_HEADERS = ['접수 시각', '모임 날짜', '이름', '휴대폰', '성별'];
const APPROVED = ['O', 'o', '○', 'Y', 'y', '승인', '✓', 'TRUE', 'true'];

function doGet() {
  return json_(Object.assign({ ok: true }, status_()));
}

function doPost(e) {
  const p = (e && e.parameter) || {};
  if (p.website) return json_({ ok: true }); // 자동 등록 방지용 숨은 칸에 값이 있으면 무시
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    if (p.service === 'join') return json_(join_(p));
    if (p.service === 'attend') return json_(attend_(p));
    return json_({ ok: false, reason: 'unknown' });
  } catch (err) {
    console.error(err);
    return json_({ ok: false, reason: 'error' });
  } finally {
    lock.releaseLock();
  }
}

/* 가입 신청 */
function join_(p) {
  const name = clean_(p.name), phone = digits_(p.phone), birth = clean_(p.birth);
  if (!name || !/^01\d{8,9}$/.test(phone) || !/^(19|20)\d{2}$/.test(birth)) return { ok: false, reason: 'invalid' };
  const row = [now_(), name, birth, clean_(p.gender), "'" + phoneFmt_(phone), clean_(p.days), clean_(p.exp), clean_(p.kinds), clean_(p.fav), clean_(p.source), ''];
  sheet_(SHEET_MEMBERS, MEMBER_HEADERS).appendRow(row);
  notify_('[써니 보드게임] 가입 신청 · ' + name,
    MEMBER_HEADERS.slice(0, -1).map((h, i) => h + ': ' + String(row[i]).replace(/^'/, '')).join('\n') +
    '\n\n승인하려면 스프레드시트 \'' + SHEET_MEMBERS + '\' 시트의 \'승인\' 칸에 O 를 적어 주세요.\n' + ss_().getUrl());
  return { ok: true };
}

/* 참가 신청 */
function attend_(p) {
  const date = clean_(p.date), name = clean_(p.name), phone = digits_(p.phone);
  if (upcoming_().indexOf(date) < 0) return Object.assign({ ok: false, reason: 'closed' }, status_());
  const member = findMember_(name, phone);
  if (!member) return Object.assign({ ok: false, reason: 'not_member' }, status_());

  const sh = sheet_(SHEET_ATTEND, ATTEND_HEADERS);
  const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, ATTEND_HEADERS.length).getValues() : [];
  if (rows.some(r => dateStr_(r[1]) === date && digits_(r[3]) === phone)) return Object.assign({ ok: false, reason: 'dup' }, status_());

  sh.appendRow([now_(), "'" + date, member.name, "'" + phoneFmt_(phone), member.gender]);
  const st = status_();
  const n = (st.counts[date] || {}).n || 0;
  if (n === MIN_PEOPLE) {
    notify_('[써니 보드게임] ' + date + ' 모임 개최 확정 (' + n + '명)',
      date + ' ' + START + ' 모임 신청이 ' + n + '명이 되어 개최가 확정되었습니다.\n회원 단톡방에 안내해 주세요.\n' + ss_().getUrl());
  }
  return Object.assign({ ok: true }, st);
}

/* 날짜별 인원: { min, counts: { 'yyyy-MM-dd': { n, f, m } } } */
function status_() {
  const days = upcoming_();
  const counts = {};
  days.forEach(d => { counts[d] = { n: 0, f: 0, m: 0 }; });
  const sh = sheet_(SHEET_ATTEND, ATTEND_HEADERS);
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, ATTEND_HEADERS.length).getValues().forEach(r => {
      const c = counts[dateStr_(r[1])];
      if (!c) return;
      c.n++;
      if (String(r[4]).indexOf('여') === 0) c.f++; else if (String(r[4]).indexOf('남') === 0) c.m++;
    });
  }
  return { min: MIN_PEOPLE, counts };
}

/* 승인된 회원 찾기: 이름과 번호가 모두 맞아야 합니다 */
function findMember_(name, phone) {
  const sh = sheet_(SHEET_MEMBERS, MEMBER_HEADERS);
  if (sh.getLastRow() < 2) return null;
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, MEMBER_HEADERS.length).getValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i];
    if (digits_(r[4]) === phone && clean_(r[1]).replace(/\s/g, '') === name.replace(/\s/g, '') && APPROVED.indexOf(String(r[10]).trim()) >= 0) {
      return { name: clean_(r[1]), gender: clean_(r[3]) };
    }
  }
  return null;
}

/* 오늘(시작 시간 전이면)부터 OPEN_DAYS일 */
function upcoming_() {
  const now = new Date();
  const passed = Utilities.formatDate(now, TZ, 'HH:mm') >= START;
  const out = [];
  for (let i = passed ? 1 : 0; out.length < OPEN_DAYS; i++) {
    out.push(Utilities.formatDate(new Date(now.getTime() + i * 864e5), TZ, 'yyyy-MM-dd'));
  }
  return out;
}

/* 도움 함수 */
// 스프레드시트: 시트에 붙은 스크립트면 그 시트를, 따로 만든 스크립트면 처음 실행할 때 '써니 보드게임 신청' 시트를 만들어 씁니다
function ss_() {
  const bound = SpreadsheetApp.getActive();
  if (bound) return bound;
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.create('써니 보드게임 신청');
  props.setProperty('SHEET_ID', ss.getId());
  return ss;
}
function sheet_(name, headers) {
  const ss = ss_();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return sh;
}
function notify_(subject, body) {
  const to = Session.getEffectiveUser().getEmail();
  if (to) MailApp.sendEmail({ to: to, subject: subject, body: body, name: '써니 보드게임' });
}
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function clean_(v) { return String(v == null ? '' : v).trim().slice(0, 200); }
function digits_(v) { return String(v == null ? '' : v).replace(/\D/g, ''); }
function phoneFmt_(d) { return d.length === 11 ? d.slice(0, 3) + '-' + d.slice(3, 7) + '-' + d.slice(7) : d.slice(0, 3) + '-' + d.slice(3, 6) + '-' + d.slice(6); }
function dateStr_(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, 'yyyy-MM-dd') : String(v).trim(); }

/* 편집기에서 한 번 실행하면 시트 두 개를 만들고 메일 권한을 요청합니다 */
function setup() {
  sheet_(SHEET_MEMBERS, MEMBER_HEADERS);
  sheet_(SHEET_ATTEND, ATTEND_HEADERS);
  const first = ss_().getSheetByName('Sheet1') || ss_().getSheetByName('시트1');
  if (first && ss_().getSheets().length > 1) ss_().deleteSheet(first);
  console.log('시트 준비 완료: ' + ss_().getUrl() + ' / 메일 받을 주소: ' + Session.getEffectiveUser().getEmail());
}
