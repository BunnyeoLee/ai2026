/**
 * AI 현장체험학습 활동지 — 저장 서버 (Google Apps Script)
 * 구글 시트에 학생 계정과 활동지 내용을 저장합니다.
 *
 * ⚠ 아래 ADMIN_PW 는 저장소(공개)에 올리지 말고,
 *   Apps Script 편집기에 붙여 넣은 뒤에만 실제 비밀번호로 바꾸세요.
 */
const ADMIN_ID = 'admin';
const ADMIN_PW = '여기에_관리자_비밀번호';

function doGet() {
  return json({ ok: true, msg: 'AI 현장체험학습 활동지 서버가 작동 중입니다.' });
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    const actions = { signup, login, load, save, adminLogin, adminList, adminDelete };
    const fn = actions[req.action];
    if (!fn) throw new Error('알 수 없는 요청입니다.');
    return json(Object.assign({ ok: true }, fn(req)));
  } catch (err) {
    return json({ ok: false, error: err.message });
  }
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- 시트 ---------- */
function sheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(headers);
    sh.getRange('A:A').setNumberFormat('@');
  }
  return sh;
}
function users_() { return sheet_('학생계정', ['이름', '비밀번호(암호화)', '가입일시']); }
function answers_() { return sheet_('활동지', ['이름', '반', '번', '제출', '수정일시', '내용(JSON)']); }

function findRow_(sh, name) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const v = sh.getRange(2, 1, last - 1, 1).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === name) return i + 2;
  return 0;
}

/* ---------- 보안 도우미 ---------- */
function secret_() {
  const p = PropertiesService.getScriptProperties();
  let s = p.getProperty('SECRET');
  if (!s) { s = Utilities.getUuid() + Utilities.getUuid(); p.setProperty('SECRET', s); }
  return s;
}
function hex_(bytes) { return bytes.map(b => ('0' + (b & 255).toString(16)).slice(-2)).join(''); }
function hash_(pw) {
  return hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, secret_() + '|' + pw, Utilities.Charset.UTF_8));
}
function sign_(s) { return hex_(Utilities.computeHmacSha256Signature(s, secret_())); }
function userToken_(name) {
  return Utilities.base64EncodeWebSafe(name, Utilities.Charset.UTF_8) + '.' + sign_('u:' + name);
}
function who_(token) {
  const parts = String(token || '').split('.');
  if (parts.length !== 2) throw new Error('다시 로그인해 주세요.');
  const name = Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString('UTF-8');
  if (sign_('u:' + name) !== parts[1]) throw new Error('다시 로그인해 주세요.');
  return name;
}
function adminToken_() { return 'admin.' + sign_('admin:' + ADMIN_PW); }
function checkAdmin_(token) { if (token !== adminToken_()) throw new Error('관리자 로그인이 필요합니다.'); }

function cleanName_(n) {
  n = String(n || '').replace(/\s+/g, '');
  if (!n || n.length > 20) throw new Error('이름을 확인해 주세요.');
  if (n.toLowerCase() === ADMIN_ID) throw new Error('사용할 수 없는 이름입니다.');
  return n;
}
function cleanPw_(p) {
  p = String(p || '').trim();
  if (!/^\d{3,10}$/.test(p)) throw new Error('학번은 숫자로 입력해 주세요. (예: 10203)');
  return p;
}

/* ---------- 학생 ---------- */
function signup(r) {
  const name = cleanName_(r.name), pw = cleanPw_(r.pw);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = users_();
    if (findRow_(sh, name)) {
      throw new Error('이미 가입된 이름입니다. 로그인해 주세요. 같은 이름의 친구가 있다면 이름 뒤에 반을 붙여 가입하세요. (예: 김민수3)');
    }
    sh.appendRow([name, hash_(pw), new Date()]);
  } finally { lock.releaseLock(); }
  return { token: userToken_(name), name: name };
}

function login(r) {
  const name = String(r.name || '').replace(/\s+/g, '');
  const pw = String(r.pw || '').trim();
  if (name.toLowerCase() === ADMIN_ID) return adminLogin(r);
  const sh = users_();
  const row = findRow_(sh, name);
  if (!row || sh.getRange(row, 2).getValue() !== hash_(pw)) {
    throw new Error('이름 또는 학번이 맞지 않습니다. 처음이라면 회원가입을 해 주세요.');
  }
  return { token: userToken_(name), name: name };
}

function load(r) {
  const name = who_(r.token);
  const sh = answers_();
  const row = findRow_(sh, name);
  if (!row) return { name: name, data: {}, submitted: false };
  const v = sh.getRange(row, 1, 1, 6).getValues()[0];
  return { name: name, data: JSON.parse(v[5] || '{}'), submitted: v[3] === '제출' };
}

function save(r) {
  const name = who_(r.token);
  const data = r.data || {};
  const text = JSON.stringify(data);
  if (text.length > 45000) throw new Error('내용이 너무 깁니다.');
  const rowValues = [name, String(data.ban || ''), String(data.bun || ''), r.submit ? '제출' : '작성 중', new Date(), text];
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = answers_();
    const row = findRow_(sh, name);
    if (row) {
      if (!r.submit && sh.getRange(row, 4).getValue() === '제출') rowValues[3] = '제출';
      sh.getRange(row, 1, 1, 6).setValues([rowValues]);
    } else {
      sh.appendRow(rowValues);
    }
  } finally { lock.releaseLock(); }
  return { savedAt: new Date().toISOString(), submitted: rowValues[3] === '제출' };
}

/* ---------- 관리자 ---------- */
function adminLogin(r) {
  if (ADMIN_PW === '여기에_관리자_비밀번호') throw new Error('Code.gs 의 ADMIN_PW 를 먼저 바꿔 주세요.');
  if (String(r.name || '').trim().toLowerCase() !== ADMIN_ID || String(r.pw || '').trim() !== ADMIN_PW) {
    throw new Error('관리자 아이디 또는 비밀번호가 맞지 않습니다.');
  }
  return { token: adminToken_(), name: ADMIN_ID, admin: true };
}

function adminList(r) {
  checkAdmin_(r.token);
  const list = {};
  const us = users_();
  if (us.getLastRow() > 1) {
    us.getRange(2, 1, us.getLastRow() - 1, 3).getValues().forEach(v => {
      list[v[0]] = { name: String(v[0]), ban: '', bun: '', status: '미작성', updated: '', data: {} };
    });
  }
  const as = answers_();
  if (as.getLastRow() > 1) {
    as.getRange(2, 1, as.getLastRow() - 1, 6).getValues().forEach(v => {
      list[v[0]] = {
        name: String(v[0]), ban: String(v[1]), bun: String(v[2]), status: String(v[3]),
        updated: v[4] ? new Date(v[4]).toISOString() : '', data: JSON.parse(v[5] || '{}')
      };
    });
  }
  return { students: Object.keys(list).map(k => list[k]) };
}

function adminDelete(r) {
  checkAdmin_(r.token);
  const name = String(r.target || '');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    [users_(), answers_()].forEach(sh => { const row = findRow_(sh, name); if (row) sh.deleteRow(row); });
  } finally { lock.releaseLock(); }
  return { deleted: name };
}
