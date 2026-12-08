/** @OnlyCurrentDoc */
/**
 * 영도 에스원지문등록관리 — Google Apps Script 백엔드
 *
 * 이 스크립트는 회사 구글 스프레드시트에 붙어(컨테이너 바인딩) 동작합니다.
 *  - "명단" 시트: 지문 등록자 데이터
 *  - "사용자" 시트: 로그인 계정 (비밀번호는 해시로만 저장)
 *
 * 처음 설치할 때:
 *  1) 프로젝트 설정 > 스크립트 속성에 ADMIN_ID, ADMIN_PASSWORD 를 넣습니다.
 *  2) 편집기에서 setup 함수를 한 번 실행합니다. (ADMIN_PASSWORD 속성은 실행 후 자동으로 지워집니다)
 *  3) 배포 > 새 배포 > 웹 앱 (실행: 나, 액세스: 모든 사용자) 로 배포하고 URL 을 웹앱 config.js 에 넣습니다.
 *
 * 관리자 비밀번호는 이 코드나 깃허브 저장소에 절대 적지 마세요.
 */

const SHEET_MEMBERS = '명단';
const SHEET_USERS = '사용자';
const TZ = 'Asia/Seoul';
const SESSION_HOURS = 12;
const MAX_PENDING = 30;

const ZONES = [
  ['yeongdo', '영도매장'],
  ['haccpOut', '해썹외부'],
  ['haccpIn', '해썹내부'],
  ['sanitary3', '위생전실3'],
  ['cafeteria', '직원식당'],
];
const M_HEAD = ['ID', '부서명', '구분', '성명', '전화번호', '등록일', '수정일']
  .concat(ZONES.map(function (z) { return z[1]; }))
  .concat(['상세(수정 금지)', '순번', '수정시각', '수정자']);
const M_COL = {}; M_HEAD.forEach(function (h, i) { M_COL[h] = i; });
const DETAIL_KEYS = ['enrolled', 'cleared', 'removeReq', 'removeDone', 'history'];

const U_HEAD = ['아이디', '이름', '부서', '연락처', '권한', '상태', '비밀번호해시', '솔트', '가입일', '처리일', '처리자', '마지막로그인'];
const ROLES = { admin: '관리자', editor: '편집', viewer: '보기' };
const ST = { pending: '대기', approved: '승인', rejected: '거절', disabled: '중지' };

/* ------------------------------------------------------------------ 진입점 */

function doGet() {
  return json_({ ok: true, app: '영도 에스원지문등록관리' });
}

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad_request', message: '요청 형식이 잘못됐어요.' }); }
  try {
    return json_(route_(req || {}));
  } catch (err) {
    return json_({ ok: false, error: err.code || 'server_error', message: err.code ? err.message : '서버 오류가 났어요. 잠시 후 다시 시도하세요.' });
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function fail_(code, message) {
  var e = new Error(message || code); e.code = code; throw e;
}

function route_(r) {
  if (r.action === 'login') return login_(r);
  if (r.action === 'signup') return signup_(r);

  var me = auth_(r.token);
  switch (r.action) {
    case 'me': return { ok: true, user: pubUser_(me) };
    case 'logout': endSession_(r.token); return { ok: true };
    case 'changePassword': return changePassword_(me, r);

    case 'list': return { ok: true, members: listMembers_(), serverTime: new Date().toISOString() };
    case 'set': needWrite_(me); return withLock_(function () { return { ok: true, member: saveMember_(r.id, r.data, me) }; });
    case 'update': needWrite_(me); return withLock_(function () { return { ok: true, member: patchMember_(r.id, r.patch, me) }; });
    case 'remove': needWrite_(me); return withLock_(function () { removeMember_(r.id); return { ok: true }; });
    case 'setMany': needWrite_(me); return withLock_(function () { return { ok: true, count: saveMany_(r.items, me) }; });

    case 'users': needAdmin_(me); return { ok: true, users: readUsers_().map(pubUser_) };
    case 'userUpdate': needAdmin_(me); return withLock_(function () { return userUpdate_(me, r); });
    case 'userResetPassword': needAdmin_(me); return withLock_(function () { return userResetPassword_(me, r); });
    case 'userDelete': needAdmin_(me); return withLock_(function () { return userDelete_(me, r); });
  }
  fail_('unknown_action', '알 수 없는 요청이에요.');
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) fail_('busy', '다른 저장이 진행 중이에요. 잠시 후 다시 시도하세요.');
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ------------------------------------------------------------------ 시트 */

function ss_() { return SpreadsheetApp.getActiveSpreadsheet(); }

function sheet_(name, head) {
  var ss = ss_();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
  }
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function membersSheet_() { return sheet_(SHEET_MEMBERS, M_HEAD); }
function usersSheet_() { return sheet_(SHEET_USERS, U_HEAD); }

function cellDate_(v) {
  if (v === '' || v === null || v === undefined) return null;
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  var s = String(v).trim();
  var m = s.match(/^(\d{2}|\d{4})\s*[.\-\/년]\s*(\d{1,2})\s*[.\-\/월]\s*(\d{1,2})/);
  if (!m) return null;
  var y = m[1].length === 2 ? 2000 + Number(m[1]) : Number(m[1]);
  return y + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
}

function cellYes_(v) { return /^(o|ㅇ|y|yes|v|✓|✔|1|true|등록)$/i.test(String(v == null ? '' : v).trim()); }

function rowToMember_(r) {
  var detail = {};
  try { detail = JSON.parse(r[M_COL['상세(수정 금지)']] || '{}') || {}; } catch (e) { detail = {}; }
  var zones = {};
  ZONES.forEach(function (z) { zones[z[0]] = cellYes_(r[M_COL[z[1]]]); });
  var seq = r[M_COL['순번']];
  var m = {
    id: String(r[M_COL.ID]),
    dept: String(r[M_COL['부서명']] || '').trim(),
    kind: String(r[M_COL['구분']] || '').trim(),
    name: String(r[M_COL['성명']] || '').trim(),
    phone: String(r[M_COL['전화번호']] || '').trim(),
    regDate: cellDate_(r[M_COL['등록일']]),
    modDate: cellDate_(r[M_COL['수정일']]),
    zones: zones,
    updatedAt: String(r[M_COL['수정시각']] || ''),
    updatedBy: String(r[M_COL['수정자']] || ''),
  };
  if (seq !== '' && seq !== null && !isNaN(Number(seq))) m.row = Number(seq);
  DETAIL_KEYS.forEach(function (k) { m[k] = detail[k] === undefined ? (k === 'cleared' || k === 'removeReq' || k === 'removeDone' ? {} : (k === 'history' ? [] : null)) : detail[k]; });
  return m;
}

function memberToRow_(m) {
  var detail = {};
  DETAIL_KEYS.forEach(function (k) { if (m[k] !== undefined) detail[k] = m[k]; });
  var row = [m.id, m.dept || '', m.kind || '', m.name || '', m.phone || '', m.regDate || '', m.modDate || ''];
  ZONES.forEach(function (z) { row.push(m.zones && m.zones[z[0]] ? 'O' : 'X'); });
  row.push(JSON.stringify(detail), m.row == null ? '' : m.row, m.updatedAt || '', m.updatedBy || '');
  return row;
}

function readMemberRows_() {
  var sh = membersSheet_();
  var n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, M_HEAD.length).getValues();
}

function listMembers_() {
  return readMemberRows_().filter(function (r) { return String(r[0]).trim() !== '' && String(r[M_COL['성명']]).trim() !== ''; }).map(rowToMember_);
}

function checkId_(id) {
  if (!/^[A-Za-z0-9_\-]{1,40}$/.test(String(id || ''))) fail_('bad_request', '잘못된 ID예요.');
  return String(id);
}

function clean_(id, data, me) {
  if (!data || typeof data !== 'object') fail_('bad_request', '저장할 내용이 없어요.');
  var m = {};
  ['dept', 'kind', 'name', 'phone', 'regDate', 'modDate', 'row'].forEach(function (k) { if (data[k] !== undefined) m[k] = data[k]; });
  DETAIL_KEYS.forEach(function (k) { if (data[k] !== undefined) m[k] = data[k]; });
  m.zones = {};
  ZONES.forEach(function (z) { m.zones[z[0]] = !!(data.zones && data.zones[z[0]]); });
  m.id = id;
  m.name = String(m.name || '').trim();
  m.dept = String(m.dept || '').trim();
  if (!m.name || !m.dept) fail_('bad_request', '부서명과 성명은 꼭 필요해요.');
  m.regDate = cellDate_(m.regDate);
  m.modDate = cellDate_(m.modDate);
  m.updatedAt = new Date().toISOString();
  m.updatedBy = me.id;
  return m;
}

function findRow_(id) {
  var sh = membersSheet_();
  var n = sh.getLastRow() - 1;
  if (n < 1) return -1;
  var ids = sh.getRange(2, 1, n, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === id) return i + 2;
  return -1;
}

function saveMember_(id, data, me) {
  id = checkId_(id);
  var m = clean_(id, data, me);
  var sh = membersSheet_();
  var at = findRow_(id);
  var row = memberToRow_(m);
  if (at > 0) sh.getRange(at, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
  return m;
}

function deepMerge_(base, patch) {
  if (patch === null || typeof patch !== 'object' || Array.isArray(patch)) return patch;
  var out = (base && typeof base === 'object' && !Array.isArray(base)) ? JSON.parse(JSON.stringify(base)) : {};
  Object.keys(patch).forEach(function (k) { out[k] = deepMerge_(out[k], patch[k]); });
  return out;
}

function patchMember_(id, patch, me) {
  id = checkId_(id);
  var at = findRow_(id);
  if (at < 0) fail_('not_found', '다른 곳에서 이 기록이 삭제됐어요.');
  var cur = rowToMember_(membersSheet_().getRange(at, 1, 1, M_HEAD.length).getValues()[0]);
  var merged = deepMerge_(cur, patch || {});
  return saveMember_(id, merged, me);
}

function removeMember_(id) {
  id = checkId_(id);
  var at = findRow_(id);
  if (at > 0) membersSheet_().deleteRow(at);
}

/** 여러 명을 한 번에 저장 (엑셀 가져오기, 데이터 이전) */
function saveMany_(items, me) {
  if (!Array.isArray(items) || !items.length) return 0;
  if (items.length > 300) fail_('bad_request', '한 번에 300명까지 저장할 수 있어요.');
  var sh = membersSheet_();
  var rows = readMemberRows_();
  var index = {};
  rows.forEach(function (r, i) { index[String(r[0])] = i; });
  items.forEach(function (it) {
    var id = checkId_(it.id);
    var row = memberToRow_(clean_(id, it.data, me));
    if (index[id] !== undefined) rows[index[id]] = row;
    else { index[id] = rows.length; rows.push(row); }
  });
  if (rows.length) sh.getRange(2, 1, rows.length, M_HEAD.length).setValues(rows);
  return items.length;
}

/* ------------------------------------------------------------------ 사용자 · 로그인 */

function hash_(pw, salt) {
  var h = salt + '|' + pw;
  for (var i = 0; i < 300; i++) {
    h = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, h + '|' + salt, Utilities.Charset.UTF_8));
  }
  return h;
}

function newSalt_() { return Utilities.getUuid().replace(/-/g, ''); }

function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }

function readUsers_() {
  var sh = usersSheet_();
  var n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, U_HEAD.length).getValues().map(function (r, i) {
    return {
      _row: i + 2, id: String(r[0]).trim(), name: String(r[1]), dept: String(r[2]), phone: String(r[3]),
      role: roleKey_(r[4]), status: statusKey_(r[5]), hash: String(r[6]), salt: String(r[7]),
      createdAt: String(r[8]), decidedAt: String(r[9]), decidedBy: String(r[10]), lastLogin: String(r[11]),
    };
  }).filter(function (u) { return u.id; });
}

function roleKey_(v) { v = String(v).trim(); for (var k in ROLES) if (k === v || ROLES[k] === v) return k; return 'viewer'; }
function statusKey_(v) { v = String(v).trim(); for (var k in ST) if (k === v || ST[k] === v) return k; return 'pending'; }

function writeUser_(u) {
  var row = [u.id, u.name || '', u.dept || '', u.phone || '', ROLES[u.role] || ROLES.viewer, ST[u.status] || ST.pending,
    u.hash, u.salt, u.createdAt || '', u.decidedAt || '', u.decidedBy || '', u.lastLogin || ''];
  var sh = usersSheet_();
  if (u._row) sh.getRange(u._row, 1, 1, row.length).setValues([row]);
  else sh.appendRow(row);
}

function findUser_(id) {
  id = String(id || '').trim().toLowerCase();
  var list = readUsers_();
  for (var i = 0; i < list.length; i++) if (list[i].id.toLowerCase() === id) return list[i];
  return null;
}

function pubUser_(u) {
  return { id: u.id, name: u.name, dept: u.dept, phone: u.phone, role: u.role, status: u.status, createdAt: u.createdAt, decidedAt: u.decidedAt, decidedBy: u.decidedBy, lastLogin: u.lastLogin };
}

function login_(r) {
  var id = String(r.id || '').trim();
  var cache = CacheService.getScriptCache();
  var fk = 'fail_' + id.toLowerCase();
  var fails = Number(cache.get(fk) || 0);
  if (fails >= 5) fail_('locked', '로그인을 5번 틀려서 10분 동안 잠겼어요.');
  var u = findUser_(id);
  if (!u || hash_(String(r.pw || ''), u.salt) !== u.hash) {
    cache.put(fk, String(fails + 1), 600);
    fail_('bad_login', '아이디 또는 비밀번호가 맞지 않아요.');
  }
  if (u.status === 'pending') fail_('pending', '관리자 승인을 기다리고 있어요. 승인 후 로그인할 수 있어요.');
  if (u.status === 'rejected') fail_('rejected', '가입 신청이 거절됐어요. 관리자에게 문의하세요.');
  if (u.status === 'disabled') fail_('disabled', '사용이 중지된 계정이에요. 관리자에게 문의하세요.');
  cache.remove(fk);
  u.lastLogin = now_();
  withLock_(function () { writeUser_(u); });
  cleanSessions_();
  var token = Utilities.getUuid() + Utilities.getUuid().slice(0, 8);
  PropertiesService.getScriptProperties().setProperty('S_' + token, JSON.stringify({ u: u.id, exp: Date.now() + SESSION_HOURS * 3600e3 }));
  return { ok: true, token: token, user: pubUser_(u) };
}

function signup_(r) {
  var id = String(r.id || '').trim();
  var pw = String(r.pw || '');
  var name = String(r.name || '').trim();
  if (!/^[A-Za-z0-9._\-]{4,30}$/.test(id)) fail_('bad_request', '아이디는 영문·숫자·점(.)·밑줄(_)·하이픈(-)으로 4~30자예요.');
  if (pw.length < 8) fail_('bad_request', '비밀번호는 8자 이상이어야 해요.');
  if (!name) fail_('bad_request', '이름을 입력하세요.');
  return withLock_(function () {
    if (findUser_(id)) fail_('exists', '이미 있는 아이디예요.');
    var pending = readUsers_().filter(function (u) { return u.status === 'pending'; }).length;
    if (pending >= MAX_PENDING) fail_('too_many', '승인 대기 중인 신청이 많아요. 관리자에게 문의하세요.');
    var salt = newSalt_();
    writeUser_({ id: id, name: name.slice(0, 40), dept: String(r.dept || '').slice(0, 40), phone: String(r.phone || '').slice(0, 20),
      role: 'viewer', status: 'pending', hash: hash_(pw, salt), salt: salt, createdAt: now_() });
    return { ok: true };
  });
}

function auth_(token) {
  if (!token) fail_('unauthorized', '로그인이 필요해요.');
  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty('S_' + token);
  if (!raw) fail_('unauthorized', '로그인이 만료됐어요. 다시 로그인하세요.');
  var s = JSON.parse(raw);
  if (s.exp < Date.now()) { props.deleteProperty('S_' + token); fail_('unauthorized', '로그인이 만료됐어요. 다시 로그인하세요.'); }
  var u = findUser_(s.u);
  if (!u || u.status !== 'approved') { props.deleteProperty('S_' + token); fail_('unauthorized', '계정을 사용할 수 없어요. 관리자에게 문의하세요.'); }
  if (s.exp - Date.now() < SESSION_HOURS * 1800e3) {
    s.exp = Date.now() + SESSION_HOURS * 3600e3;
    props.setProperty('S_' + token, JSON.stringify(s));
  }
  return u;
}

function endSession_(token) { if (token) PropertiesService.getScriptProperties().deleteProperty('S_' + token); }

function cleanSessions_() {
  var props = PropertiesService.getScriptProperties();
  var all = props.getProperties();
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('S_') !== 0) return;
    try { if (JSON.parse(all[k]).exp < Date.now()) props.deleteProperty(k); } catch (e) { props.deleteProperty(k); }
  });
}

function endSessionsOf_(userId) {
  var props = PropertiesService.getScriptProperties();
  var all = props.getProperties();
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('S_') !== 0) return;
    try { if (JSON.parse(all[k]).u === userId) props.deleteProperty(k); } catch (e) { }
  });
}

function needWrite_(me) { if (me.role !== 'admin' && me.role !== 'editor') fail_('forbidden', '보기 전용 계정이에요. 수정하려면 관리자에게 편집 권한을 요청하세요.'); }
function needAdmin_(me) { if (me.role !== 'admin') fail_('forbidden', '관리자만 할 수 있어요.'); }

function changePassword_(me, r) {
  if (hash_(String(r.oldPw || ''), me.salt) !== me.hash) fail_('bad_login', '지금 비밀번호가 맞지 않아요.');
  var pw = String(r.newPw || '');
  if (pw.length < 8) fail_('bad_request', '새 비밀번호는 8자 이상이어야 해요.');
  return withLock_(function () {
    var u = findUser_(me.id);
    u.salt = newSalt_(); u.hash = hash_(pw, u.salt);
    writeUser_(u);
    return { ok: true };
  });
}

function adminsLeft_(exceptId) {
  return readUsers_().filter(function (u) { return u.role === 'admin' && u.status === 'approved' && u.id !== exceptId; }).length;
}

function userUpdate_(me, r) {
  var u = findUser_(r.id);
  if (!u) fail_('not_found', '없는 사용자예요.');
  var role = r.role ? roleKey_(r.role) : u.role;
  var status = r.status ? statusKey_(r.status) : u.status;
  var losesAdmin = u.role === 'admin' && u.status === 'approved' && (role !== 'admin' || status !== 'approved');
  if (losesAdmin && adminsLeft_(u.id) === 0) fail_('last_admin', '관리자가 최소 한 명은 있어야 해요.');
  u.role = role; u.status = status; u.decidedAt = now_(); u.decidedBy = me.id;
  writeUser_(u);
  if (status !== 'approved') endSessionsOf_(u.id);
  return { ok: true, user: pubUser_(u) };
}

function userResetPassword_(me, r) {
  var u = findUser_(r.id);
  if (!u) fail_('not_found', '없는 사용자예요.');
  var pw = String(r.pw || '');
  if (pw.length < 8) fail_('bad_request', '임시 비밀번호는 8자 이상이어야 해요.');
  u.salt = newSalt_(); u.hash = hash_(pw, u.salt); u.decidedAt = now_(); u.decidedBy = me.id;
  writeUser_(u);
  endSessionsOf_(u.id);
  return { ok: true };
}

function userDelete_(me, r) {
  var u = findUser_(r.id);
  if (!u) return { ok: true };
  if (u.id === me.id) fail_('bad_request', '자기 계정은 지울 수 없어요.');
  if (u.role === 'admin' && u.status === 'approved' && adminsLeft_(u.id) === 0) fail_('last_admin', '관리자가 최소 한 명은 있어야 해요.');
  usersSheet_().deleteRow(u._row);
  endSessionsOf_(u.id);
  return { ok: true };
}

/* ------------------------------------------------------------------ 설치 · 관리 함수 (편집기에서 직접 실행) */

/** 처음 한 번 실행: 시트를 만들고, 스크립트 속성의 ADMIN_ID / ADMIN_PASSWORD 로 관리자 계정을 만듭니다. */
function setup() {
  var m = membersSheet_();
  m.getRange(1, 1, m.getMaxRows(), M_HEAD.length).setNumberFormat('@');
  var u = usersSheet_();
  u.getRange(1, 1, u.getMaxRows(), U_HEAD.length).setNumberFormat('@');
  u.hideColumns(7, 2); // 비밀번호해시, 솔트 열 숨김

  var props = PropertiesService.getScriptProperties();
  var adminId = (props.getProperty('ADMIN_ID') || '').trim();
  var adminPw = props.getProperty('ADMIN_PASSWORD') || '';
  if (adminId && adminPw) {
    withLock_(function () {
      var ex = findUser_(adminId);
      var salt = newSalt_();
      var user = ex || { id: adminId, name: '관리자', dept: '', phone: '', createdAt: now_() };
      user.role = 'admin'; user.status = 'approved'; user.salt = salt; user.hash = hash_(adminPw, salt);
      user.decidedAt = now_(); user.decidedBy = 'setup';
      writeUser_(user);
    });
    props.deleteProperty('ADMIN_PASSWORD');
    Logger.log('관리자 계정 준비 완료: ' + adminId + ' (ADMIN_PASSWORD 속성은 지웠어요)');
  } else {
    Logger.log('시트 준비 완료. 관리자 계정을 만들려면 스크립트 속성에 ADMIN_ID 와 ADMIN_PASSWORD 를 넣고 다시 실행하세요.');
  }
}
