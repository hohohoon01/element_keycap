/**
 * 원소 키캡 메이커 — 구글 시트 서버 (Apps Script)
 * 붙여 넣는 곳: 구글 시트 → 확장 프로그램 → Apps Script → Code.gs 전체를 이 내용으로 바꾸기
 */

// ▼ 꼭 바꿔 주세요: 선생님 페이지 비밀번호
const ADMIN_PASSWORD = '여기에-비밀번호';
const CLASSES = 6;      // 반 수
const MAX_NO = 40;      // 번호 최댓값(여유 있게)

const HEAD = ['번호', '이름', '단어', '1번 칸', '2번 칸', '3번 칸', '4번 칸', '저장 시각', '데이터', '작품명', '원소 특징', '단어 의미', '최애 칸', '이유'];
const DATA_COL = 9; // 숨긴 '데이터' 열 위치 (바꾸지 마세요)
const STATE = '완료 현황';

/* 처음 한 번 실행: 시트 탭을 만들고 권한을 승인해요 */
function setup() {
  stateSheet_();
  for (let b = 1; b <= CLASSES; b++) sheetOf_(b);
}

function doGet() {
  return json_({ ok: true, msg: '원소 키캡 메이커 서버가 켜져 있어요' });
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const fns = { load: load_, save: save_, admin: admin_, classData: classData_, complete: complete_, del: del_ };
    const fn = fns[req.action];
    if (!fn) return json_({ ok: false, msg: '알 수 없는 요청이에요' });
    return json_(fn(req));
  } catch (err) {
    return json_({ ok: false, msg: err.message });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 시트 ---------- */
function sheetOf_(ban) {
  ban = Number(ban);
  if (!(ban >= 1 && ban <= CLASSES)) throw new Error('반 번호가 올바르지 않아요');
  const ss = SpreadsheetApp.getActive();
  const name = ban + '반';
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(HEAD);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#85CED1');
    sh.hideColumns(DATA_COL);
  } else if (sh.getLastColumn() < HEAD.length) {
    // 예전 버전 시트에 '작품 설명서' 열 머리글을 더해요
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#85CED1');
  }
  return sh;
}

function stateSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(STATE);
  if (!sh) {
    sh = ss.insertSheet(STATE, 0);
    sh.appendRow(['반', '완료', '완료 시각']);
    for (let b = 1; b <= CLASSES; b++) sh.appendRow([b + '반', false, '']);
    sh.getRange(2, 2, CLASSES, 1).insertCheckboxes();
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#85CED1');
  }
  return sh;
}

function isLocked_(ban) {
  return stateSheet_().getRange(Number(ban) + 1, 2).getValue() === true;
}

function findRow_(sh, no) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const nos = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < nos.length; i++) if (Number(nos[i][0]) === Number(no)) return i + 2;
  return 0;
}

function mask_(name) {
  const s = String(name);
  return s.length <= 2 ? s[0] + '*' : s[0] + '*'.repeat(s.length - 2) + s[s.length - 1];
}

function checkStudent_(r) {
  const ban = Number(r.ban), no = Number(r.no), name = String(r.name || '').trim();
  if (!(ban >= 1 && ban <= CLASSES)) throw new Error('반 번호가 올바르지 않아요');
  if (!(no >= 1 && no <= MAX_NO)) throw new Error('번호가 올바르지 않아요');
  if (!/^[가-힣]{2,5}$/.test(name)) throw new Error('이름이 올바르지 않아요');
  return { ban: ban, no: no, name: name };
}

/* ---------- 학생 ---------- */
function load_(r) {
  const s = checkStudent_(r);
  const sh = sheetOf_(s.ban), row = findRow_(sh, s.no), locked = isLocked_(s.ban);
  if (!row) return { ok: true, status: 'new', locked: locked };
  const v = sh.getRange(row, 1, 1, DATA_COL).getValues()[0];
  if (String(v[1]).trim() !== s.name) return { ok: true, status: 'conflict', locked: locked, savedName: mask_(v[1]) };
  return { ok: true, status: 'mine', locked: locked, data: JSON.parse(v[DATA_COL - 1] || '{}') };
}

function save_(r) {
  const s = checkStudent_(r);
  const slots = Array.isArray(r.slots) ? r.slots : [];
  if (slots.length !== 4) return { ok: false, msg: '키캡 4칸이 모두 필요해요' };
  const clean = slots.map(function (x) {
    if (x && x.type === 'el') {
      const z = Number(x.z);
      if (!(z >= 1 && z <= 118)) throw new Error('원소 번호가 올바르지 않아요');
      return { type: 'el', z: z, sym: String(x.sym || '').replace(/[^A-Za-z]/g, '').slice(0, 2) };
    }
    if (x && x.type === 'emoji') {
      const ch = String(x.ch || '').slice(0, 8);
      if (!ch || /^[=+\-@]/.test(ch)) throw new Error('꾸미기 칸이 올바르지 않아요');
      return { type: 'emoji', ch: ch };
    }
    throw new Error('빈 칸이 있어요');
  });
  const word = String(r.word || '').replace(/[^A-Za-z·]/g, '').slice(0, 20);
  const d = r.desc || {};
  const txt = function (x, n) { return String(x || '').replace(/[\u0000-\u0009\u000B-\u001F]/g, '').trim().slice(0, n); };
  const desc = {
    title: txt(d.title, 30),
    meaning: txt(d.meaning, 300),
    fav: Number(d.fav) >= 0 && Number(d.fav) <= 3 ? Number(d.fav) : -1,
    reason: txt(d.reason, 300),
    feats: (Array.isArray(d.feats) ? d.feats : []).slice(0, 4).map(function (f) {
      return { z: Number(f.z) || 0, text: txt(f.text, 200) };
    })
  };
  if (!desc.title || !desc.meaning || desc.fav < 0 || !desc.reason) return { ok: false, msg: '작품 설명서를 모두 적어 주세요' };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (isLocked_(s.ban)) return { ok: false, code: 'locked', msg: '선생님이 이 반을 완료해서 더 고칠 수 없어요' };
    const sh = sheetOf_(s.ban);
    const row = findRow_(sh, s.no);
    if (row && String(sh.getRange(row, 2).getValue()).trim() !== s.name) {
      return { ok: false, code: 'conflict', msg: s.no + '번은 이미 다른 이름으로 저장돼 있어요. 번호를 확인해 주세요' };
    }
    const cells = clean.map(function (x) { return x.type === 'el' ? x.sym + ' (' + x.z + ')' : x.ch; });
    const data = { word: word, slots: clean.map(function (x) { return x.type === 'el' ? { type: 'el', z: x.z } : { type: 'emoji', ch: x.ch }; }), desc: desc };
    const safe = function (t) { return /^[=+\-@]/.test(t) ? "'" + t : t; };
    const featTxt = desc.feats.filter(function (f) { return f.text; }).map(function (f) {
      const c = clean.filter(function (x) { return x.type === 'el' && x.z === f.z; })[0];
      return (c ? c.sym : f.z) + ': ' + f.text;
    }).join('\n');
    const vals = [s.no, s.name, word].concat(cells, [new Date(), JSON.stringify(data),
      safe(desc.title), safe(featTxt), safe(desc.meaning), cells[desc.fav], safe(desc.reason)]);
    if (row) {
      sh.getRange(row, 1, 1, HEAD.length).setValues([vals]);
    } else {
      sh.appendRow(vals);
      sh.getRange(2, 1, sh.getLastRow() - 1, HEAD.length).sort(1);
    }
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 선생님 ---------- */
function checkPw_(r) {
  if (String(r.pw || '') !== ADMIN_PASSWORD) throw new Error('비밀번호가 맞지 않아요');
}

function admin_(r) {
  checkPw_(r);
  const st = stateSheet_().getRange(2, 1, CLASSES, 3).getValues();
  const classes = [];
  for (let b = 1; b <= CLASSES; b++) {
    const sh = sheetOf_(b);
    classes.push({ ban: b, saved: Math.max(0, sh.getLastRow() - 1), done: st[b - 1][1] === true, doneAt: st[b - 1][2] ? String(st[b - 1][2]) : '' });
  }
  return { ok: true, classes: classes };
}

function classData_(r) {
  checkPw_(r);
  const sh = sheetOf_(r.ban), last = sh.getLastRow();
  const rows = last < 2 ? [] : sh.getRange(2, 1, last - 1, DATA_COL).getValues().map(function (v) {
    return { no: Number(v[0]), name: String(v[1]), word: String(v[2]), time: v[7] ? String(v[7]) : '', data: JSON.parse(v[DATA_COL - 1] || '{}') };
  });
  return { ok: true, ban: Number(r.ban), done: isLocked_(r.ban), rows: rows };
}

function complete_(r) {
  checkPw_(r);
  const ban = Number(r.ban);
  if (!(ban >= 1 && ban <= CLASSES)) throw new Error('반 번호가 올바르지 않아요');
  const sh = stateSheet_();
  sh.getRange(ban + 1, 2, 1, 2).setValues([[!!r.done, r.done ? new Date() : '']]);
  return { ok: true, ban: ban, done: !!r.done };
}

function del_(r) {
  checkPw_(r);
  const ban = Number(r.ban), no = Number(r.no);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheetOf_(ban), row = findRow_(sh, no);
    if (!row) return { ok: false, msg: no + '번 기록을 찾지 못했어요. 새로고침해 주세요' };
    if (r.name && String(sh.getRange(row, 2).getValue()).trim() !== String(r.name).trim()) {
      return { ok: false, msg: '시트 내용이 바뀌었어요. 새로고침한 뒤 다시 해 주세요' };
    }
    sh.deleteRow(row);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}
