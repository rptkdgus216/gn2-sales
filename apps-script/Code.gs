/**
 * ============================================================
 *  경남2사무소 영업활동 대시보드 v2 — 데이터 API (Google Apps Script)
 * ============================================================
 *  - 비밀번호: [프로젝트 설정] → [스크립트 속성] 에 OFFICE_PASSWORD 추가
 *  - 데이터 시트
 *      방문기록 : 방문 1건 = 1행 (웹앱 입력 폼이 여기에 쌓음)
 *      거래처   : 거래처 마스터 (담당자, 집중품목, 성향태그 등)
 *      품목     : 제안 품목 목록 (+ 자동 인식용 별칭)
 *      담당자   : 직원 목록 (+ 평가실적 탭의 이전 담당자 이름)
 *      N월 평가실적 / 27년 N월 평가실적 : 매월 본사 실적을 붙여넣는 탭 (기존 방식 유지)
 */

var SHEETS = { VISIT: '방문기록', ACCOUNT: '거래처', PRODUCT: '품목', STAFF: '담당자' };

var VISIT_HEADERS = ['ID', '방문일', '방문자', '거래처코드', '거래처명', '제안품목', '제안내용', '반응',
  '결과', '다음액션', '다음예정일', '동행', '입력일시', '출처', '비고', '수정일시'];
/** 구분: 방문처 / DCM(도매 매출자료로 평가 — 방문 통계에서 제외)
 *  거래처코드가 아직 없는 신규처는 TMP-0001 같은 임시코드를 쓰고, 실적이 나오면 "실적 연결"로 진짜 코드로 바꿉니다. */
var ACCOUNT_HEADERS = ['거래처코드', '거래처명', '담당자', '구분', '진료과', '집중품목', '성향태그', '메모', '사용여부', '추가코드'];
/* 추가코드: 같은 거래처가 평가실적에 다른 코드로도 잡힐 때 (쉼표로 구분) — 실적을 주 코드에 합산 */
var ACCOUNT_TYPES = ['방문처', 'DCM'];
var PRODUCT_HEADERS = ['품목명', '별칭(쉼표로 구분)', '사용여부'];
var STAFF_HEADERS = ['이름', '사용여부', '이전 담당자 이름(쉼표로 구분)'];

var REACTIONS = ['긍정', '보류', '거절'];
var COMPANIONS = ['CM', 'PM', '소장'];

/** "N월 평가실적" 처럼 연도가 없는 탭의 연도 */
var DEFAULT_SALES_YEAR = 2026;
var TOKEN_SECONDS = 6 * 3600;

var DEFAULT_STAFF = [
  ['이수빈', 'Y', '구원모'],
  ['김준영', 'Y', ''],
  ['유승태', 'Y', ''],
  ['장문수', 'Y', ''],
  ['정재은', 'Y', ''],
  ['고현민', 'Y', '박준수, 계상현']
];

/** [품목명, 별칭] — 품목 시트에서 언제든 수정 가능 */
var DEFAULT_PRODUCTS = [
  ['펙수클루', '펙, 팩수'], ['바로에젯', '바로에, 바/, /바'], ['실리스칸', '실리, 실/, /실'], ['이스미젠', '이스미'],
  ['웰체크', '웰만사, 웰체'], ['일만사', '웰만사'], ['옵티나', '옵티'],
  ['페라미빅트', ''], ['카트BP', ''], ['클린콜', ''], ['웨이메드 엔도', '웨이메드'],
  ['우루사', ''], ['스토보클로', '스토보'], ['엔블로', ''], ['나보타', ''], ['브리바탑', ''],
  ['코그테라', ''], ['루피어데포', '루피어'], ['오스테오시그널', ''], ['압솔라', ''],
  ['올메텍', '올메'], ['크레젯', ''], ['푸루나졸', ''], ['제미메트', ''], ['스피로킷', ''],
  ['닥터빌', ''], ['리브레', ''], ['이지에프MD스프레이', '이지에프MD, MD스프레이'], ['니어에이드', ''],
  ['글리아타민', ''], ['에티아', ''], ['thynC', '씽크'], ['e-DToD', '']
];

/* =========================== API 진입 =========================== */
/*  화면(index.html)은 GitHub Pages 에 있고, 이 스크립트는 데이터 창구(API) 역할만 합니다.
 *  화면 → POST { fn, token, args } → { ok, data | error }                                    */

var API_ = {
  login: login,
  getBootstrap: getBootstrap,
  getDashboard: getDashboard,
  getAccountDetail: getAccountDetail,
  saveVisit: saveVisit,
  updateVisit: updateVisit,
  updateAccountProfile: updateAccountProfile,
  addAccount: addAccount,
  linkAccountCode: linkAccountCode,
  mergeAccountCode: mergeAccountCode,
  adminRun: adminRun
};

/**
 * 관리 작업을 API 로 실행 (편집기에서 함수를 직접 돌리지 않아도 됨). 사무소 비밀번호 필요.
 * task: status | removeHwangDuplicate | setupSheets | previewMigration | migrateLegacy
 *       updateProducts (payload: { remove: ['품목명', …], add: [['품목명', '별칭'], …] })
 */
function adminRun(token, password, task, payload) {
  var real = PropertiesService.getScriptProperties().getProperty('OFFICE_PASSWORD');
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get('login_fails') || 0);
  if (fails >= 10) throw new Error('로그인 실패가 많아 10분 동안 잠겼습니다.');
  if (!real || String(password) !== String(real)) {
    cache.put('login_fails', String(fails + 1), 600);
    throw new Error('비밀번호가 올바르지 않습니다.');
  }
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var info = {
    spreadsheet: ss ? ss.getName() : null,
    spreadsheetId: ss ? ss.getId() : null,
    sheets: ss ? ss.getSheets().map(function (s) { return s.getName() + ' (' + s.getLastRow() + '행)'; }) : []
  };
  if (task === 'status') return info;
  if (task === 'updateProducts') { var up = updateProducts_(payload || {}); bumpCache_(); return up; }
  var tasks = {
    removeHwangDuplicate: removeHwangDuplicate,
    setupSheets: setupSheets,
    previewMigration: previewMigration,
    migrateLegacy: migrateLegacy
  };
  if (!Object.prototype.hasOwnProperty.call(tasks, task)) throw new Error('알 수 없는 작업입니다.');
  tasks[task]();
  bumpCache_();
  return { log: Logger.getLog() };
}

function doPost(e) {
  var out;
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var fn = Object.prototype.hasOwnProperty.call(API_, req.fn) ? API_[req.fn] : null;
    if (!fn) throw new Error('알 수 없는 요청입니다.');
    var args = Array.isArray(req.args) ? req.args : [];
    var data = req.fn === 'login' ? fn(args[0]) : fn.apply(null, [req.token].concat(args));
    out = { ok: true, data: data === undefined ? null : data };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** 브라우저로 주소를 직접 열었을 때: 작동 확인용 */
function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true, service: '경남2사무소 영업활동 API' }))
    .setMimeType(ContentService.MimeType.JSON);
}

/* =========================== 인증 =========================== */

function login(password) {
  var real = PropertiesService.getScriptProperties().getProperty('OFFICE_PASSWORD');
  if (!real) throw new Error('비밀번호가 아직 설정되지 않았습니다. 관리자에게 문의하세요.');
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get('login_fails') || 0);
  if (fails >= 10) throw new Error('로그인 실패가 많아 10분 동안 잠겼습니다.');
  if (String(password) !== String(real)) {
    cache.put('login_fails', String(fails + 1), 600);
    throw new Error('비밀번호가 올바르지 않습니다.');
  }
  var token = Utilities.getUuid();
  cache.put('tok_' + token, '1', TOKEN_SECONDS);
  return token;
}

function requireAuth_(token) {
  var cache = CacheService.getScriptCache();
  if (!token || !cache.get('tok_' + token)) throw new Error('AUTH_EXPIRED');
  cache.put('tok_' + token, '1', TOKEN_SECONDS); // 사용 중이면 연장
}

/* =========================== 웹앱 API =========================== */

/** 처음 접속 시: 입력 폼과 필터에 필요한 기본 목록 */
function getBootstrap(token) {
  requireAuth_(token);
  var b = cachedData_(false).boot;
  b.today = fmtDate_(new Date());
  return b;
}

/**
 * 대시보드 전체 데이터 (방문 본문 제외 — 상세는 getAccountDetail)
 * force: true 면 캐시를 무시하고 시트를 새로 읽음 (화면의 🔄 새로고침 버튼)
 */
function getDashboard(token, force) {
  requireAuth_(token);
  return cachedData_(!!force).dash;
}

/** 거래처 1곳의 전체 히스토리 (캐시에서 꺼냄) */
function getAccountDetail(token, code) {
  requireAuth_(token);
  code = String(code);
  var d = cachedData_(false).detail;
  var visits = (d.visitsByCode[code] || []).slice();
  visits.sort(function (a, b) { return a.date < b.date ? 1 : a.date > b.date ? -1 : 0; });
  return { account: d.accountsByCode[code] || null, visits: visits, sales: d.salesByCode[code] || {} };
}

/* =========================== 캐시 =========================== */
/*  시트를 매번 읽으면 10초 이상 걸려서, 계산 결과를 압축해 CacheService 에 보관합니다.
 *  - 앱에서 저장·수정하면 즉시 비움 (bumpCache_)
 *  - 시트를 직접 고친 경우(평가실적 붙여넣기 등)는 최대 CACHE_TTL 초 뒤 또는 🔄 새로고침 때 반영  */

var CACHE_TTL = 1800;          // 30분 (예약 실행이 5분마다 새로 만듦)
var CACHE_CHUNK = 90000;       // CacheService 값 1개 최대 100KB

function cacheVersion_() {
  var c = CacheService.getScriptCache();
  var v = c.get('data_ver');
  if (!v) { v = String(Date.now()); c.put('data_ver', v, 21600); }
  return v;
}

function bumpCache_() {
  CacheService.getScriptCache().put('data_ver', String(Date.now()), 21600);
}

function cachePutBig_(key, obj) {
  try {
    var gz = Utilities.gzip(Utilities.newBlob(JSON.stringify(obj), 'application/json'));
    var b64 = Utilities.base64Encode(gz.getBytes());
    var n = Math.ceil(b64.length / CACHE_CHUNK);
    if (n > 80) return;
    var m = {};
    for (var i = 0; i < n; i++) m[key + '_' + i] = b64.substr(i * CACHE_CHUNK, CACHE_CHUNK);
    m[key + '_n'] = String(n);
    CacheService.getScriptCache().putAll(m, CACHE_TTL);
  } catch (e) { /* 캐시 실패는 무시 (다음 요청에서 다시 계산) */ }
}

function cacheGetBig_(key) {
  try {
    var c = CacheService.getScriptCache();
    var n = Number(c.get(key + '_n') || 0);
    if (!n) return null;
    var keys = [];
    for (var i = 0; i < n; i++) keys.push(key + '_' + i);
    var got = c.getAll(keys), b64 = '';
    for (var j = 0; j < n; j++) { if (got[keys[j]] == null) return null; b64 += got[keys[j]]; }
    var blob = Utilities.newBlob(Utilities.base64Decode(b64), 'application/x-gzip');
    return JSON.parse(Utilities.ungzip(blob).getDataAsString('UTF-8'));
  } catch (e) { return null; }
}

/** 캐시에 있으면 꺼내고, 없으면 시트를 읽어 계산한 뒤 저장 */
function cachedData_(force) {
  var ver = cacheVersion_();
  if (!force) {
    var dash = cacheGetBig_('dash_' + ver), boot = cacheGetBig_('boot_' + ver), detail = cacheGetBig_('det_' + ver);
    if (dash && boot && detail) return { dash: dash, boot: boot, detail: detail };
  } else {
    bumpCache_(); ver = cacheVersion_();
  }
  // 동시에 들어온 요청이 같은 계산을 두 번 하지 않도록 잠금 후 한 번 더 확인
  var lock = LockService.getScriptLock();
  var locked = lock.tryLock(30000);
  try {
    if (locked && !force) {
      var d2 = cacheGetBig_('dash_' + ver), b2 = cacheGetBig_('boot_' + ver), t2 = cacheGetBig_('det_' + ver);
      if (d2 && b2 && t2) return { dash: d2, boot: b2, detail: t2 };
    }
    var data = buildData_();
    cachePutBig_('dash_' + ver, data.dash);
    cachePutBig_('boot_' + ver, data.boot);
    cachePutBig_('det_' + ver, data.detail);
    return data;
  } finally {
    if (locked) lock.releaseLock();
  }
}

/** 최근 기록(마지막 400줄)에서 같은 방문일·방문자·거래처·한일·결과가 있으면 그 ID 를 돌려줌 */
function findDuplicateVisit_(sh, date, visitor, code, proposal, result) {
  var last = sh.getLastRow();
  if (last < 2) return '';
  var n = Math.min(400, last - 1);
  var vals = sh.getRange(last - n + 1, 1, n, 9).getValues();   // ID ~ 결과
  for (var i = vals.length - 1; i >= 0; i--) {
    var r = vals[i];
    if (fmtDate_(r[1]) === date && String(r[2]) === visitor && normalizeCode_(r[3]) === code &&
        String(r[6]).replace(/^'/, '').trim() === proposal && String(r[8]).replace(/^'/, '').trim() === result) {
      return String(r[0]);
    }
  }
  return '';
}

/** 방문 저장 후: 캐시를 통째로 비우지 않고 새 기록 한 줄만 덧붙임 (다음 사람이 기다리지 않도록) */
function patchCacheAfterSave_(v) {
  try {
    var ver = cacheVersion_();
    var dash = cacheGetBig_('dash_' + ver), det = cacheGetBig_('det_' + ver);
    if (!dash || !det) { bumpCache_(); return; }
    dash.visits.push([v.date, v.visitor, v.code, v.reaction]);
    var cur = dash.lastVisit[v.code];
    if (!cur || v.date >= cur.date) {
      dash.lastVisit[v.code] = { date: v.date, visitor: v.visitor, reaction: v.reaction,
        result: v.result.slice(0, 140), nextAction: v.nextAction, nextDate: v.nextDate };
    }
    dash.generatedAt = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm');
    (det.visitsByCode[v.code] = det.visitsByCode[v.code] || []).push(v);
    cachePutBig_('dash_' + ver, dash);
    cachePutBig_('det_' + ver, det);
  } catch (e) { bumpCache_(); }
}

/** 방문 수정 후: 캐시의 해당 기록을 바꾸고, 대시보드용 요약을 다시 계산 */
function patchCacheAfterUpdate_(v, oldCode) {
  try {
    var ver = cacheVersion_();
    var dash = cacheGetBig_('dash_' + ver), det = cacheGetBig_('det_' + ver);
    if (!dash || !det) { bumpCache_(); return; }
    [oldCode, v.code].forEach(function (c) {
      if (det.visitsByCode[c]) det.visitsByCode[c] = det.visitsByCode[c].filter(function (x) { return x.id !== v.id; });
    });
    (det.visitsByCode[v.code] = det.visitsByCode[v.code] || []).push(v);
    var light = [], last = {};
    Object.keys(det.visitsByCode).forEach(function (c) {
      det.visitsByCode[c].forEach(function (x) {
        light.push([x.date, x.visitor, x.code, x.reaction]);
        var cur = last[x.code];
        if (!cur || x.date >= cur.date) {
          last[x.code] = { date: x.date, visitor: x.visitor, reaction: x.reaction,
            result: String(x.result).slice(0, 140), nextAction: x.nextAction, nextDate: x.nextDate };
        }
      });
    });
    dash.visits = light; dash.lastVisit = last;
    dash.generatedAt = Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm');
    cachePutBig_('dash_' + ver, dash);
    cachePutBig_('det_' + ver, det);
  } catch (e) { bumpCache_(); }
}

/* ---------- 예약 실행: 근무 시간에 5분마다 캐시를 미리 만들어 둠 ---------- */

/** 편집기에서 한 번 실행: 5분마다 warmCache 가 돌도록 예약 (권한 승인 필요) */
function installWarmup() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'warmCache') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('warmCache').timeBased().everyMinutes(5).create();
  warmCache(true);
  Logger.log('예약 실행 설치 완료: 근무 시간(7~22시)에 5분마다 캐시를 새로 만듭니다.');
}

/** 예약 실행을 끄고 싶을 때 */
function removeWarmup() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'warmCache') ScriptApp.deleteTrigger(t);
  });
  Logger.log('예약 실행을 껐습니다.');
}

function warmCache(always) {
  var h = Number(Utilities.formatDate(new Date(), 'Asia/Seoul', 'H'));
  if (always !== true && (h < 7 || h >= 22)) return;   // 밤에는 쉼 (실행 시간 한도 절약)
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(5000)) return;                     // 다른 계산·저장이 진행 중이면 이번 회차는 건너뜀
  try {
    var ver = cacheVersion_();
    var data = buildData_();
    cachePutBig_('dash_' + ver, data.dash);
    cachePutBig_('boot_' + ver, data.boot);
    cachePutBig_('det_' + ver, data.detail);
  } finally {
    lock.releaseLock();
  }
}

/**
 * 평가실적에는 있는데 '거래처' 탭에 없는 거래처코드를 자동으로 등록 (구분: 방문처)
 *  - 같은 거래처 여부는 거래처코드(추가코드 포함)로만 판단
 *  - 사용여부 N 으로 꺼 둔 거래처는 다시 넣지 않음
 */
function autoRegisterAccounts_(sales, allAccounts) {
  var used = usedCodes_(allAccounts);
  var codes = Object.keys(sales.byCode).filter(function (c) { return !used[c] && !isTmpCode_(c); });
  if (!codes.length) return [];
  var t = readTable_(SHEETS.ACCOUNT);
  var today = fmtDate_(new Date());
  var added = [];
  var rows = codes.map(function (code) {
    var info = sales.info[code] || {};
    var a = { code: code, name: info.name || code, owner: info.owner || '', dept: '', type: '방문처', focus: '',
      tags: '', memo: '평가실적 자동 등록 (' + today + ')', active: true, extraCodes: [] };
    added.push(a);
    var v = { '거래처코드': a.code, '거래처명': a.name, '담당자': a.owner, '구분': '방문처', '메모': a.memo, '사용여부': 'Y' };
    return t.headers.map(function (h) { return v[h] !== undefined ? v[h] : ''; });
  });
  var start = t.sheet.getLastRow() + 1;
  var cCode = t.headers.indexOf('거래처코드');
  t.sheet.getRange(start, cCode + 1, rows.length, 1).setNumberFormat('@');
  t.sheet.getRange(start, 1, rows.length, t.headers.length).setValues(rows);
  return added;
}

/** 시트 전체를 읽어 화면에 필요한 데이터를 한 번에 계산 */
function buildData_() {
  var staff = getStaff_();
  var allAccounts = getAccounts_(true);               // 사용 안 함(N) 포함
  var sales = readSales_(staff.alias);
  var added = autoRegisterAccounts_(sales, allAccounts);
  var accounts = allAccounts.concat(added).filter(function (a) { return a.active; });
  var visits = readVisits_();

  var byCode = {}, accountsByCode = {}, salesByCode = {};
  accounts.forEach(function (a) {
    var sa = accountSales_(a, sales.byCode);
    byCode[a.code] = {
      code: a.code, name: a.name, owner: a.owner, type: a.type, dept: a.dept, focus: a.focus,
      tags: a.tags, extraCodes: a.extraCodes, sales: sa, registered: true
    };
    accountsByCode[a.code] = a;
    salesByCode[a.code] = sa;
  });
  var used = usedCodes_(accounts);
  // 평가실적에는 있지만 거래처 시트에 없는 곳 (합계가 본사 자료와 맞도록 포함)
  Object.keys(sales.byCode).forEach(function (code) {
    if (used[code]) return;
    var info = sales.info[code] || {};
    byCode[code] = {
      code: code, name: info.name || code, owner: info.owner || '(미지정)', type: '방문처', dept: '', focus: '',
      tags: '', sales: sales.byCode[code], registered: false
    };
    salesByCode[code] = sales.byCode[code];
  });

  var light = [], last = {}, visitsByCode = {};
  visits.forEach(function (v) {
    light.push([v.date, v.visitor, v.code, v.reaction]);
    (visitsByCode[v.code] = visitsByCode[v.code] || []).push(v);
    var cur = last[v.code];
    if (!cur || v.date >= cur.date) {
      last[v.code] = {
        date: v.date, visitor: v.visitor, reaction: v.reaction,
        result: String(v.result).slice(0, 140), nextAction: v.nextAction, nextDate: v.nextDate
      };
    }
  });

  return {
    dash: {
      accounts: Object.keys(byCode).map(function (k) { return byCode[k]; }),
      visits: light,                 // [date, visitor, code, reaction]
      lastVisit: last,
      staff: staff.names,
      warnings: sales.warnings,
      generatedAt: Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd HH:mm')
    },
    boot: {
      staff: staff.names,
      products: getProducts_().filter(function (p) { return p.active; }).map(function (p) { return p.name; }),
      accounts: accounts.map(function (a) { return { code: a.code, name: a.name, owner: a.owner, type: a.type }; }),
      reactions: REACTIONS,
      companions: COMPANIONS
    },
    detail: { visitsByCode: visitsByCode, accountsByCode: accountsByCode, salesByCode: salesByCode }
  };
}

/** 방문 기록 저장 */
function saveVisit(token, p) {
  requireAuth_(token);
  // 검사용 목록은 캐시에서 (없으면 시트에서)
  var cachedBoot = cacheGetBig_('boot_' + cacheVersion_());
  var staff = cachedBoot ? cachedBoot.staff : getStaff_().names;
  var accounts = cachedBoot ? cachedBoot.accounts : getAccounts_();
  var acc = accounts.filter(function (a) { return a.code === String(p.code); })[0];

  var date = parseDate_(p.date);
  if (!date) throw new Error('방문일을 확인해 주세요.');
  if (staff.indexOf(p.visitor) === -1) throw new Error('방문자를 선택해 주세요.');
  if (!acc) throw new Error('거래처를 선택해 주세요.');
  if (REACTIONS.indexOf(p.reaction) === -1) throw new Error('원장님 반응을 선택해 주세요.');
  if (!String(p.proposal || '').trim()) throw new Error('제안 내용(한일)을 입력해 주세요.');
  if (!String(p.result || '').trim()) throw new Error('결과(원장님 코멘트)를 입력해 주세요.');
  if (!String(p.nextAction || '').trim()) throw new Error('다음 액션을 입력해 주세요.');
  var nextDate = parseDate_(p.nextDate);
  if (!nextDate) throw new Error('다음 예정일을 입력해 주세요.');

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_(SHEETS.VISIT);
    // ① 같은 요청을 다시 보낸 경우 (응답이 늦어 저장을 또 누름 등): 처음 저장한 기록으로 응답
    var cache = CacheService.getScriptCache();
    var reqKey = p.requestId ? 'req_' + String(p.requestId).slice(0, 80) : '';
    if (reqKey) { var prev = cache.get(reqKey); if (prev) return prev; }
    // ② 같은 내용이 이미 저장돼 있으면 새로 쓰지 않음
    var dupId = findDuplicateVisit_(sh, fmtDate_(date), p.visitor, acc.code, String(p.proposal || '').trim(), String(p.result || '').trim());
    if (dupId) { if (reqKey) cache.put(reqKey, dupId, 21600); return dupId; }
    var id = 'V' + Utilities.formatDate(new Date(), tz_(), 'yyMMddHHmmss') + Math.floor(Math.random() * 90 + 10);
    sh.appendRow([
      id, date, p.visitor, acc.code, acc.name,
      (p.products || []).join(', '), clean_(p.proposal), p.reaction, clean_(p.result),
      clean_(p.nextAction), nextDate || '', (p.companions || []).join(', '),
      new Date(), '웹입력', ''
    ]);
    var r = sh.getLastRow();
    sh.getRange(r, 2).setNumberFormat('yyyy-mm-dd');
    sh.getRange(r, 11).setNumberFormat('yyyy-mm-dd');
    patchCacheAfterSave_({
      id: id, date: fmtDate_(date), visitor: p.visitor, code: acc.code, name: acc.name,
      products: (p.products || []).join(', '), proposal: String(p.proposal || '').trim(), reaction: p.reaction,
      result: String(p.result || '').trim(), nextAction: String(p.nextAction || '').trim(), nextDate: fmtDate_(nextDate),
      companions: (p.companions || []).join(', '), source: '웹입력', note: ''
    });
    if (reqKey) cache.put(reqKey, id, 21600);
    return id;
  } finally {
    lock.releaseLock();
  }
}

/**
 * 방문 기록 수정 — 앱으로 입력한 기록(출처 '웹입력')만. 삭제는 없음.
 * 바뀐 칸을 덮어쓰고 '수정일시'를 남깁니다.
 */
function updateVisit(token, id, p) {
  requireAuth_(token);
  id = String(id || '');
  var cachedBoot = cacheGetBig_('boot_' + cacheVersion_());
  var staff = cachedBoot ? cachedBoot.staff : getStaff_().names;
  var accounts = cachedBoot ? cachedBoot.accounts : getAccounts_();
  var acc = accounts.filter(function (a) { return a.code === String(p.code); })[0];

  var date = parseDate_(p.date);
  if (!date) throw new Error('방문일을 확인해 주세요.');
  if (staff.indexOf(p.visitor) === -1) throw new Error('방문자를 선택해 주세요.');
  if (!acc) throw new Error('거래처를 선택해 주세요.');
  if (REACTIONS.indexOf(p.reaction) === -1) throw new Error('원장님 반응을 선택해 주세요.');
  if (!String(p.proposal || '').trim()) throw new Error('제안 내용(한일)을 입력해 주세요.');
  if (!String(p.result || '').trim()) throw new Error('결과(원장님 코멘트)를 입력해 주세요.');
  if (!String(p.nextAction || '').trim()) throw new Error('다음 액션을 입력해 주세요.');
  var nextDate = parseDate_(p.nextDate);
  if (!nextDate) throw new Error('다음 예정일을 입력해 주세요.');

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = sheet_(SHEETS.VISIT);
    var last = sh.getLastRow();
    if (last < 2) throw new Error('기록을 찾을 수 없습니다.');
    var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (x) { return String(x).trim(); });
    var cId = head.indexOf('ID'), cSrc = head.indexOf('출처'), cMod = head.indexOf('수정일시'), cCode = head.indexOf('거래처코드');
    if (cMod === -1) {                                  // 예전 시트: '수정일시' 열 추가
      cMod = head.length;
      sh.getRange(1, cMod + 1).setValue('수정일시').setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
    }
    var ids = sh.getRange(2, cId + 1, last - 1, 1).getValues();
    var rowNo = -1;
    for (var i = 0; i < ids.length; i++) { if (String(ids[i][0]) === id) { rowNo = i + 2; break; } }
    if (rowNo === -1) throw new Error('기록을 찾을 수 없습니다. 새로고침 후 다시 시도해 주세요.');
    var src = String(sh.getRange(rowNo, cSrc + 1).getValue());
    if (src !== '웹입력') throw new Error('앱으로 입력한 기록만 수정할 수 있습니다.');
    var oldCode = normalizeCode_(sh.getRange(rowNo, cCode + 1).getValue());

    // 방문일 ~ 동행 (2~12열)을 한 번에 덮어쓰기
    sh.getRange(rowNo, 2, 1, 11).setValues([[
      date, p.visitor, acc.code, acc.name,
      (p.products || []).join(', '), clean_(p.proposal), p.reaction, clean_(p.result),
      clean_(p.nextAction), nextDate, (p.companions || []).join(', ')
    ]]);
    sh.getRange(rowNo, 2).setNumberFormat('yyyy-mm-dd');
    sh.getRange(rowNo, 11).setNumberFormat('yyyy-mm-dd');
    var now = new Date();
    sh.getRange(rowNo, cMod + 1).setValue(now).setNumberFormat('yyyy-mm-dd hh:mm');

    var v = {
      id: id, date: fmtDate_(date), visitor: p.visitor, code: acc.code, name: acc.name,
      products: (p.products || []).join(', '), proposal: String(p.proposal || '').trim(), reaction: p.reaction,
      result: String(p.result || '').trim(), nextAction: String(p.nextAction || '').trim(), nextDate: fmtDate_(nextDate),
      companions: (p.companions || []).join(', '), source: '웹입력', note: '',
      modifiedAt: Utilities.formatDate(now, tz_(), 'yyyy-MM-dd HH:mm')
    };
    patchCacheAfterUpdate_(v, oldCode);
    return v;
  } finally {
    lock.releaseLock();
  }
}

/** 거래처 프로필(거래처명·구분·진료과·집중품목·성향태그·메모) 수정 */
function updateAccountProfile(token, code, profile) {
  requireAuth_(token);
  code = String(code);
  if (profile.name !== undefined) {
    profile.name = String(profile.name || '').trim();
    if (!profile.name) throw new Error('거래처명을 입력해 주세요.');
  }
  var t = readTable_(SHEETS.ACCOUNT);
  var row = t.rows.filter(function (r) { return normalizeCode_(r['거래처코드']) === String(code); })[0];
  if (!row) throw new Error('거래처를 찾을 수 없습니다.');
  var set = function (h, v) {
    var c = t.headers.indexOf(h);
    if (c !== -1) t.sheet.getRange(row._row, c + 1).setValue(clean_(v));
  };
  var oldName = String(row['거래처명'] || '').trim();
  if (profile.name !== undefined && profile.name !== oldName) {
    set('거래처명', profile.name);
    renameInVisits_(code, profile.name);
  }
  if (ACCOUNT_TYPES.indexOf(profile.type) !== -1) set('구분', profile.type);
  set('진료과', profile.dept);
  if (profile.focus !== undefined) set('집중품목', profile.focus);
  set('성향태그', profile.tags);
  set('메모', profile.memo);
  patchCacheAccount_(String(code), profile);
  return true;
}

/** 거래처명을 바꾸면 방문기록에 적힌 거래처명도 같이 바꿈 */
function renameInVisits_(code, name) {
  var sh = sheet_(SHEETS.VISIT);
  var last = sh.getLastRow();
  if (last < 2) return;
  var cCode = VISIT_HEADERS.indexOf('거래처코드'), cName = VISIT_HEADERS.indexOf('거래처명');
  var vals = sh.getRange(2, cCode + 1, last - 1, 2).getValues();   // 거래처코드, 거래처명 (붙어 있는 열)
  var changed = false;
  var names = vals.map(function (r) {
    if (normalizeCode_(r[0]) === code && String(r[1]) !== name) { changed = true; return [name]; }
    return [r[1]];
  });
  if (changed) sh.getRange(2, cName + 1, last - 1, 1).setValues(names);
}

/** 프로필 수정 후: 캐시의 해당 거래처 정보만 바꿈 (전체 재계산 없이) */
function patchCacheAccount_(code, profile) {
  try {
    var ver = cacheVersion_();
    var dash = cacheGetBig_('dash_' + ver), det = cacheGetBig_('det_' + ver), boot = cacheGetBig_('boot_' + ver);
    if (!dash || !det || !boot) { bumpCache_(); return; }
    var f = {};
    if (ACCOUNT_TYPES.indexOf(profile.type) !== -1) f.type = profile.type;
    ['name', 'dept', 'focus', 'tags', 'memo'].forEach(function (k) { if (profile[k] !== undefined) f[k] = String(profile[k] || '').trim(); });
    dash.accounts.forEach(function (a) { if (a.code === code) Object.keys(f).forEach(function (k) { if (k !== 'memo') a[k] = f[k]; }); });
    if (det.accountsByCode[code]) Object.keys(f).forEach(function (k) { det.accountsByCode[code][k] = f[k]; });
    boot.accounts.forEach(function (a) { if (a.code === code) { if (f.type) a.type = f.type; if (f.name) a.name = f.name; } });
    if (f.name) (det.visitsByCode[code] || []).forEach(function (v) { v.name = f.name; });
    cachePutBig_('dash_' + ver, dash);
    cachePutBig_('det_' + ver, det);
    cachePutBig_('boot_' + ver, boot);
  } catch (e) { bumpCache_(); }
}

/**
 * 거래처 추가 (방문 입력 화면의 "+ 신규 거래처", 또는 평가실적에만 있는 곳 등록)
 * 거래처코드를 모르면 비워두면 TMP-0001 형식의 임시코드가 붙습니다.
 */
function addAccount(token, p) {
  requireAuth_(token);
  var name = clean_(p.name);
  if (!name) throw new Error('거래처명을 입력해 주세요.');
  if (getStaff_().names.indexOf(p.owner) === -1) throw new Error('담당자를 선택해 주세요.');
  var code = '';
  if (String(p.code || '').trim()) {
    code = normalizeCode_(p.code);
    if (!code || isTmpCode_(code)) throw new Error('거래처코드는 숫자만 입력해 주세요. 모르면 비워두세요.');
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var t = readTable_(SHEETS.ACCOUNT);
    var codes = t.rows.map(function (r) { return normalizeCode_(r['거래처코드']); });
    if (code && usedCodes_(getAccounts_(true))[code]) throw new Error('이미 등록된 거래처코드입니다. (추가코드 포함)');
    var dupName = t.rows.some(function (r) { return String(r['거래처명']).trim() === name && String(r['사용여부']).trim().toUpperCase() !== 'N'; });
    if (dupName) throw new Error('같은 이름의 거래처가 이미 있습니다. 신규처에 실적을 붙이려면 거래처 상세 화면의 "실적 연결"을 이용하세요.');
    if (!code) code = nextTmpCode_(codes);
    var type = p.type === 'DCM' ? 'DCM' : '방문처';
    var values = { '거래처코드': code, '거래처명': name, '담당자': p.owner, '구분': type, '사용여부': 'Y' };
    t.sheet.appendRow(t.headers.map(function (h) { return values[h] || ''; }));
    t.sheet.getRange(t.sheet.getLastRow(), t.headers.indexOf('거래처코드') + 1).setNumberFormat('@').setValue(code);
    bumpCache_();
    return { code: code, name: name, owner: p.owner, type: type };
  } finally {
    lock.releaseLock();
  }
}

/**
 * 임시코드(TMP-0001) 신규처에 실적이 나오기 시작하면 진짜 거래처코드로 바꿔 실적을 이어붙임.
 * 거래처 시트의 코드와, 방문기록에 남아있는 같은 임시코드를 모두 바꿉니다.
 */
function linkAccountCode(token, tmpCode, realCode) {
  requireAuth_(token);
  tmpCode = String(tmpCode);
  realCode = normalizeCode_(realCode);
  if (!isTmpCode_(tmpCode)) throw new Error('임시코드 거래처만 연결할 수 있습니다.');
  if (!realCode || isTmpCode_(realCode)) throw new Error('연결할 거래처코드(숫자)를 입력해 주세요.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var t = readTable_(SHEETS.ACCOUNT);
    var row = t.rows.filter(function (r) { return normalizeCode_(r['거래처코드']) === tmpCode; })[0];
    if (!row) throw new Error('거래처를 찾을 수 없습니다.');
    var taken = !!usedCodes_(getAccounts_(true))[realCode];
    if (taken) throw new Error('이 거래처코드는 이미 거래처 시트에 있습니다.');
    t.sheet.getRange(row._row, t.headers.indexOf('거래처코드') + 1).setNumberFormat('@').setValue(realCode);

    var vs = sheet_(SHEETS.VISIT);
    var moved = 0;
    if (vs.getLastRow() > 1) {
      var col = vs.getRange(2, VISIT_HEADERS.indexOf('거래처코드') + 1, vs.getLastRow() - 1, 1);
      var vals = col.getValues().map(function (r) {
        if (normalizeCode_(r[0]) === tmpCode) { moved++; return [realCode]; }
        return r;
      });
      if (moved) col.setValues(vals);
    }
    bumpCache_();
    return { code: realCode, movedVisits: moved };
  } finally {
    lock.releaseLock();
  }
}

/* =========================== 데이터 읽기 =========================== */

function getStaff_() {
  var t = readTable_(SHEETS.STAFF);
  var names = [], alias = {};
  t.rows.forEach(function (r) {
    var n = String(r[STAFF_HEADERS[0]] || '').trim();
    if (!n) return;
    alias[n] = n;
    String(r[STAFF_HEADERS[2]] || '').split(',').forEach(function (old) {
      old = old.trim();
      if (old) alias[old] = n;
    });
    if (String(r[STAFF_HEADERS[1]]).trim().toUpperCase() !== 'N') names.push(n);
  });
  return { names: names, alias: alias };
}

function getAccounts_(includeInactive) {
  return readTable_(SHEETS.ACCOUNT).rows.map(function (r) {
    return {
      code: normalizeCode_(r['거래처코드']), name: String(r['거래처명'] || '').trim(),
      owner: String(r['담당자'] || '').trim(), dept: String(r['진료과'] || ''),
      type: String(r['구분'] || '').trim() === 'DCM' ? 'DCM' : '방문처',
      focus: String(r['집중품목'] || ''),
      tags: String(r['성향태그'] || ''), memo: String(r['메모'] || ''),
      active: String(r['사용여부']).trim().toUpperCase() !== 'N',
      extraCodes: String(r['추가코드'] || '').split(',').map(normalizeCode_).filter(String)
    };
  }).filter(function (a) { return a.code && (a.active || includeInactive); });
}

/** 주 코드 + 추가코드의 월별 실적 합산 */
function accountSales_(acc, byCode) {
  var out = {};
  [acc.code].concat(acc.extraCodes || []).forEach(function (c) {
    var s = byCode[c] || {};
    Object.keys(s).forEach(function (ym) { out[ym] = (out[ym] || 0) + s[ym]; });
  });
  return out;
}

/** 거래처 시트에서 이미 쓰고 있는 코드 (주 코드 + 추가코드) */
function usedCodes_(accounts) {
  var m = {};
  accounts.forEach(function (a) { m[a.code] = a.code; (a.extraCodes || []).forEach(function (c) { m[c] = a.code; }); });
  return m;
}

/** 평가실적에만 있는 코드를 기존 거래처의 추가코드로 합치기 (같은 병원이 코드 2개인 경우) */
function mergeAccountCode(token, mainCode, extraCode) {
  requireAuth_(token);
  extraCode = normalizeCode_(extraCode);
  if (!extraCode || isTmpCode_(extraCode)) throw new Error('합칠 거래처코드를 확인해 주세요.');
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (usedCodes_(getAccounts_(true))[extraCode]) throw new Error('이 코드는 이미 거래처 시트에 등록되어 있습니다.');
    var t = readTable_(SHEETS.ACCOUNT);
    var row = t.rows.filter(function (r) { return normalizeCode_(r['거래처코드']) === String(mainCode); })[0];
    if (!row) throw new Error('합칠 대상 거래처를 찾을 수 없습니다.');
    var c = t.headers.indexOf('추가코드');
    if (c === -1) throw new Error("거래처 시트에 '추가코드' 열이 없습니다. 관리자가 setupSheets() 를 한 번 더 실행해 주세요.");
    var cur = String(row['추가코드'] || '').split(',').map(function (x) { return x.trim(); }).filter(String);
    cur.push(extraCode);
    t.sheet.getRange(row._row, c + 1).setNumberFormat('@').setValue(cur.join(', '));
    bumpCache_();
    return true;
  } finally {
    lock.releaseLock();
  }
}

/** 품목 비활성화(사용여부 N — 과거 기록은 그대로 유지)·추가·재활성화 */
function updateProducts_(p) {
  var t = readTable_(SHEETS.PRODUCT);
  var nameCol = 1, aliasCol = 2, useCol = 3;
  var byName = {};
  t.rows.forEach(function (r) { byName[String(r[PRODUCT_HEADERS[0]]).trim()] = r; });
  var done = [];
  (p.remove || []).forEach(function (n) {
    var r = byName[String(n).trim()];
    if (r) { t.sheet.getRange(r._row, useCol).setValue('N'); done.push('삭제: ' + n); }
    else done.push('없음(건너뜀): ' + n);
  });
  (p.add || []).forEach(function (a) {
    var n = String(a[0]).trim(), alias = String(a[1] || '');
    if (!n) return;
    var r = byName[n];
    if (r) {
      t.sheet.getRange(r._row, useCol).setValue('Y');
      if (alias) t.sheet.getRange(r._row, aliasCol).setValue(alias);
      done.push('다시 사용: ' + n);
    } else {
      t.sheet.appendRow([n, alias, 'Y']);
      done.push('추가: ' + n);
    }
  });
  return { result: done, products: getProducts_().filter(function (x) { return x.active; }).map(function (x) { return x.name; }) };
}

function getProducts_() {
  return readTable_(SHEETS.PRODUCT).rows.map(function (r) {
    return { name: String(r[PRODUCT_HEADERS[0]] || '').trim(), active: String(r[PRODUCT_HEADERS[2]]).trim().toUpperCase() !== 'N' };
  }).filter(function (p) { return p.name; });
}

function readVisits_() {
  return readTable_(SHEETS.VISIT).rows.map(function (r) {
    return {
      id: String(r['ID']), date: fmtDate_(r['방문일']), visitor: String(r['방문자'] || ''),
      code: normalizeCode_(r['거래처코드']), name: String(r['거래처명'] || ''),
      products: String(r['제안품목'] || ''), proposal: String(r['제안내용'] || ''),
      reaction: String(r['반응'] || ''), result: String(r['결과'] || ''),
      nextAction: String(r['다음액션'] || ''), nextDate: fmtDate_(r['다음예정일']),
      companions: String(r['동행'] || ''), source: String(r['출처'] || ''), note: String(r['비고'] || ''),
      modifiedAt: r['수정일시'] ? Utilities.formatDate(new Date(r['수정일시']), tz_(), 'yyyy-MM-dd HH:mm') : ''
    };
  }).filter(function (v) { return v.date && v.code; });
}

/**
 * "N월 평가실적" / "27년 N월 평가실적" 탭을 모두 읽어 거래처코드별 월 실적으로 합산
 *  - 같은 거래처코드의 서로 다른 시퀀스는 합산
 *  - 같은 거래처코드+시퀀스가 두 번 나오면 첫 번째 값만 쓰고 경고 표시 (기존 시트와 동일한 방식)
 */
function readSales_(alias) {
  var byCode = {}, info = {}, warnings = [];
  var re = /^\s*(?:(\d{2,4})\s*년\s*)?(\d{1,2})\s*월\s*평가실적\s*$/;
  SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(function (sh) {
    var m = sh.getName().match(re);
    if (!m) return;
    var year = m[1] ? Number(m[1].length === 2 ? '20' + m[1] : m[1]) : DEFAULT_SALES_YEAR;
    var ym = year + '-' + pad2_(m[2]);
    var vals = sh.getDataRange().getValues();
    if (vals.length < 2) return;
    var h = vals[0].map(function (x) { return String(x).replace(/\s+/g, ''); });
    var find = function (pred) { for (var i = 0; i < h.length; i++) if (pred(h[i])) return i; return -1; };
    var cMgr = find(function (x) { return x === '담당자'; });
    var cCode = find(function (x) { return x === '거래처코드'; });
    var cSeq = find(function (x) { return x === '시퀀스'; });
    var cName = find(function (x) { return x === '거래처명'; });
    var cVal = find(function (x) { return x.indexOf('최종실적') === 0; });
    if (cCode < 0 || cVal < 0) { warnings.push(sh.getName() + ': "거래처코드" 또는 "최종실적" 열을 찾지 못했습니다.'); return; }
    var seen = {};
    for (var r = 1; r < vals.length; r++) {
      var code = normalizeCode_(vals[r][cCode]);
      if (!code) continue;
      var v = toNumber_(vals[r][cVal]);
      var key = code + '&' + (cSeq >= 0 ? vals[r][cSeq] : '');
      if (seen[key]) {
        warnings.push(sh.getName() + ': ' + (vals[r][cName] || code) + ' (' + code + ') 이(가) 중복으로 들어 있어 첫 번째 값만 반영했습니다.');
        continue;
      }
      seen[key] = true;
      byCode[code] = byCode[code] || {};
      byCode[code][ym] = (byCode[code][ym] || 0) + v;
      var mgr = cMgr >= 0 ? String(vals[r][cMgr] || '').trim() : '';
      if (!info[code] || ym >= info[code].ym) {
        info[code] = { ym: ym, name: cName >= 0 ? String(vals[r][cName] || '').trim() : '', owner: alias[mgr] || mgr };
      }
    }
  });
  return { byCode: byCode, info: info, warnings: warnings };
}

/* =========================== 초기 설정 (편집기에서 1회 실행) =========================== */

function setupSheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var ensure = function (name, headers) {
    var sh = ss.getSheetByName(name);
    var created = false;
    if (!sh) { sh = ss.insertSheet(name); created = true; }
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
    return { sheet: sh, created: created };
  };

  ensure(SHEETS.VISIT, VISIT_HEADERS);

  var staff = ensure(SHEETS.STAFF, STAFF_HEADERS);
  if (staff.sheet.getLastRow() === 1) staff.sheet.getRange(2, 1, DEFAULT_STAFF.length, 3).setValues(DEFAULT_STAFF);

  var prod = ensure(SHEETS.PRODUCT, PRODUCT_HEADERS);
  if (prod.sheet.getLastRow() === 1) {
    prod.sheet.getRange(2, 1, DEFAULT_PRODUCTS.length, 3).setValues(DEFAULT_PRODUCTS.map(function (p) { return [p[0], p[1], 'Y']; }));
  }

  var acc = ensure(SHEETS.ACCOUNT, ACCOUNT_HEADERS);
  var legacy = readLegacyAccounts_();
  if (acc.sheet.getLastRow() === 1) {
    var tmpNo = 0;
    var rows = legacy.map(function (a) {
      var code = a.code || ('TMP-' + ('000' + (++tmpNo)).slice(-4));
      return [code, a.name, a.owner, a.dcm ? 'DCM' : '방문처', '', a.focus, '', '', 'Y', a.extra || ''];
    });
    if (rows.length) {
      acc.sheet.getRange(2, 1, rows.length, 1).setNumberFormat('@');
      acc.sheet.getRange(2, ACCOUNT_HEADERS.length, rows.length, 1).setNumberFormat('@');
      acc.sheet.getRange(2, 1, rows.length, ACCOUNT_HEADERS.length).setValues(rows);
    }
    Logger.log('거래처 ' + rows.length + '곳 등록 (임시코드 ' + tmpNo + '곳, DCM ' + legacy.filter(function (a) { return a.dcm; }).length + '곳)');
  } else {
    // 이전 버전으로 이미 만든 거래처 시트: '구분' 열이 없으면 추가하고 DCM 표시
    var head = acc.sheet.getRange(1, 1, 1, acc.sheet.getLastColumn()).getValues()[0].map(String);
    if (head.indexOf('구분') === -1) {
      var col = head.length + 1;
      acc.sheet.getRange(1, col).setValue('구분').setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
      var dcmCodes = {};
      legacy.forEach(function (a) { if (a.dcm && a.code) dcmCodes[a.code] = true; });
      var cCode = head.indexOf('거래처코드');
      var n = acc.sheet.getLastRow() - 1;
      if (n > 0) {
        var codes = acc.sheet.getRange(2, cCode + 1, n, 1).getValues();
        acc.sheet.getRange(2, col, n, 1).setValues(codes.map(function (r) { return [dcmCodes[normalizeCode_(r[0])] ? 'DCM' : '방문처']; }));
      }
      Logger.log("거래처 시트에 '구분' 열을 추가했습니다. (MBO 열은 더 이상 쓰지 않으니 지워도 됩니다)");
    }
    head = acc.sheet.getRange(1, 1, 1, acc.sheet.getLastColumn()).getValues()[0].map(String);
    if (head.indexOf('추가코드') === -1) {
      var col2 = head.length + 1;
      acc.sheet.getRange(1, col2).setValue('추가코드').setFontWeight('bold').setBackground('#1e293b').setFontColor('#ffffff');
      var iCode = head.indexOf('거래처코드');
      var n2 = acc.sheet.getLastRow() - 1;
      if (n2 > 0) {
        var codes2 = acc.sheet.getRange(2, iCode + 1, n2, 1).getValues();
        acc.sheet.getRange(2, col2, n2, 1).setNumberFormat('@')
          .setValues(codes2.map(function (r) { return [(LEGACY_EXTRA_CODES[normalizeCode_(r[0])] || []).join(', ')]; }));
      }
      Logger.log("거래처 시트에 '추가코드' 열을 추가했습니다.");
    }
  }

  var tz = ss.getSpreadsheetTimeZone(), stz = Session.getScriptTimeZone();
  Logger.log('설정 완료. 스프레드시트 시간대=' + tz + ', 스크립트 시간대=' + stz);
  if (tz !== stz) Logger.log('⚠ 두 시간대가 다릅니다. 둘 다 Asia/Seoul 로 맞춰 주세요. (날짜가 하루씩 밀릴 수 있음)');
}

/* =========================== 공통 유틸 =========================== */

function sheet_(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('"' + name + '" 시트가 없습니다. 관리자가 setupSheets() 를 먼저 실행해야 합니다.');
  return sh;
}

function readTable_(name) {
  var sh = sheet_(name);
  var vals = sh.getDataRange().getValues();
  var headers = (vals[0] || []).map(function (x) { return String(x).trim(); });
  var rows = [];
  for (var i = 1; i < vals.length; i++) {
    var o = { _row: i + 1 }, empty = true;
    for (var j = 0; j < headers.length; j++) {
      o[headers[j]] = vals[i][j];
      if (vals[i][j] !== '' && vals[i][j] !== null) empty = false;
    }
    if (!empty) rows.push(o);
  }
  return { sheet: sh, headers: headers, rows: rows };
}

function tz_() { return Session.getScriptTimeZone() || 'Asia/Seoul'; }

function fmtDate_(v) {
  if (v === null || v === undefined || v === '') return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return isNaN(v.getTime()) ? '' : Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  }
  var m = String(v).trim().match(/^(\d{4})[-.\/]\s*(\d{1,2})[-.\/]\s*(\d{1,2})/);
  return m ? m[1] + '-' + pad2_(m[2]) + '-' + pad2_(m[3]) : '';
}

function parseDate_(s) {
  var m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null;
}

function toNumber_(v) {
  if (typeof v === 'number') return v;
  var n = parseFloat(String(v || '').replace(/[,"\s원]/g, ''));
  return isNaN(n) ? 0 : n;
}

function isTmpCode_(c) { return /^TMP-\d+$/.test(String(c)); }

function nextTmpCode_(codes) {
  var max = 0;
  codes.forEach(function (c) { var m = /^TMP-(\d+)$/.exec(c); if (m) max = Math.max(max, Number(m[1])); });
  return 'TMP-' + ('000' + (max + 1)).slice(-4);
}

/** 시트 수식 주입 방지 + 길이 제한 */
function clean_(v) {
  var s = String(v === undefined || v === null ? '' : v).trim().slice(0, 3000);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}


/* ============================================================
 *  기존 "개인별 주차 시트" → "방문기록" 시트 1회 이관 (관리 작업)
 * ============================================================ */

/** 이관 대상 개인 시트 이름 (= 현재 담당자) */
var LEGACY_SHEETS = ['이수빈', '김준영', '유승태', '장문수', '정재은', '고현민'];

/** 기존 시트가 기록된 연도 */
var LEGACY_YEAR = 2026;

/**
 * 시트 주인과 실제 방문자가 달랐던 기간.
 * to: 이 날짜(또는 달)까지는 name 이 방문한 것으로 기록합니다. ('2026-04' = 4월 말까지, '2026-09-14' = 9/14까지)
 *  - 고현민 시트: 박준수(~4월) → 계상현 소장(5월) → 고현민(6월~)
 *  - 이수빈 시트: 구원모(~9/14, 인수인계 방문 포함) → 이수빈(9/15 "인수인계로 첫 방문"부터)
 */
var LEGACY_AUTHORS = {
  '고현민': [
    { to: '2026-04', name: '박준수' },
    { to: '2026-05', name: '계상현' }
  ],
  '이수빈': [
    { to: '2026-09-14', name: '구원모' }
  ]
};

/**
 * 기존 시트에 거래처코드가 비어 있던 곳 중, 평가실적의 거래처와 같은 곳으로 확인된 곳 (2026-11 소장님 확인)
 * key: '담당자|기존 시트의 거래처명'
 */
var LEGACY_CODE_FIX = {
  '장문수|거제의원': '10115243',
  '장문수|문영일이비인후과': '10094138',
  '정재은|안내과의원': '10030490',
  '이수빈|연아통증의학과의원': '10064568',
  '유승태|김양수소아과': '10057615',
  '고현민|한빛재활의학과': '10090186'
};

/** 한 거래처가 평가실적에 코드 여러 개로 잡히는 경우 (주 코드: 추가 코드들) */
var LEGACY_EXTRA_CODES = {
  '10053211': ['10089780']   // 강앤심내과의원
};

/* ------------------------------------------------------------------ */

function previewMigration() {
  var result = buildLegacyVisits_();
  Logger.log('이관 예정 방문 건수: ' + result.visits.length);
  Logger.log('날짜를 추정한 건수(본문에 일자 없음): ' + result.stats.estimatedDate);
  Logger.log('할일만 있고 결과가 없어 제외한 칸: ' + result.stats.todoOnly);
  Logger.log('"DCM처/휴가" 등 상태 표시라 제외한 칸: ' + result.stats.statusOnly);
  Object.keys(result.stats.bySheet).forEach(function (k) {
    Logger.log('  - ' + k + ': ' + result.stats.bySheet[k] + '건');
  });
  result.visits.slice(0, 15).forEach(function (v) {
    Logger.log(v.date + ' | ' + v.visitor + ' | ' + v.accountName + ' | ' + v.products + ' | ' + String(v.result).slice(0, 50));
  });
}

function migrateLegacy() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEETS.VISIT);
  if (!sh) throw new Error('먼저 setupSheets() 를 실행하세요.');

  // 중복 이관 방지
  var existing = sh.getLastRow() > 1 ? sh.getRange(2, VISIT_HEADERS.indexOf('출처') + 1, sh.getLastRow() - 1, 1).getValues() : [];
  var already = existing.some(function (r) { return String(r[0]).indexOf('이관') === 0; });
  if (already) {
    throw new Error('이미 이관된 기록이 있습니다. 다시 이관하려면 방문기록 시트에서 출처가 "이관"으로 시작하는 행을 지운 뒤 실행하세요.');
  }

  var result = buildLegacyVisits_();
  var now = new Date();
  var rows = result.visits.map(function (v, i) {
    var p = v.date.split('-');
    return [
      'L' + LEGACY_YEAR + '-' + ('0000' + (i + 1)).slice(-5),
      new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2])),
      v.visitor, v.accountCode, v.accountName, v.products, v.todo, '', v.result,
      '', '', v.companions, now, v.source, v.note, ''
    ];
  });
  if (rows.length) {
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, VISIT_HEADERS.length).setValues(rows);
    sh.getRange(2, 2, sh.getLastRow() - 1, 1).setNumberFormat('yyyy-mm-dd');
  }
  Logger.log('이관 완료: ' + rows.length + '건');
}

/* ------------------------------------------------------------------ */

function buildLegacyVisits_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var products = loadProductMatchers_();
  var all = [];
  var stats = { estimatedDate: 0, todoOnly: 0, statusOnly: 0, bySheet: {} };
  // 거래처코드가 없던 곳은 거래처 시트의 임시코드(TMP-xxxx)로 연결
  var codeLookup = {};
  var acc = ss.getSheetByName(SHEETS.ACCOUNT);
  if (acc && acc.getLastRow() > 1) {
    var av = acc.getDataRange().getValues();
    var ah = av[0].map(String);
    var iC = ah.indexOf('거래처코드'), iN = ah.indexOf('거래처명'), iO = ah.indexOf('담당자');
    for (var i = 1; i < av.length; i++) {
      var c = normalizeCode_(av[i][iC]);
      if (isTmpCode_(c)) codeLookup[String(av[i][iO]).trim() + '|' + String(av[i][iN]).trim()] = c;
    }
  }
  LEGACY_SHEETS.forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) return;
    var values = sh.getDataRange().getValues();
    var out = parseLegacySheet_(name, values, LEGACY_YEAR, products, LEGACY_AUTHORS[name] || [], codeLookup);
    stats.estimatedDate += out.estimatedDate;
    stats.todoOnly += out.todoOnly;
    stats.statusOnly += out.statusOnly;
    stats.bySheet[name] = out.visits.length;
    all = all.concat(out.visits);
  });
  all.sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : 0; });
  return { visits: all, stats: stats };
}

/**
 * 개인 시트 1장을 방문 단위로 분해 (순수 함수 — 시트 접근 없음)
 * values: getDataRange().getValues() 결과
 */
function parseLegacySheet_(owner, values, year, products, authors, codeLookup) {
  var hdrIdx = -1;
  for (var i = 0; i < Math.min(values.length, 10); i++) {
    if (values[i].map(String).indexOf('거래처명') !== -1) { hdrIdx = i; break; }
  }
  if (hdrIdx < 1) return { visits: [], estimatedDate: 0, todoOnly: 0 };
  var hdr = values[hdrIdx].map(function (x) { return String(x).trim(); });
  var weekRow = values[hdrIdx - 1];
  var colName = hdr.indexOf('거래처명');
  var colCode = hdr.indexOf('거래처 코드') !== -1 ? hdr.indexOf('거래처 코드') : hdr.indexOf('거래처코드');

  // 1) 주차 묶음 찾기: "결과" 열마다, 바로 앞의 "할일/한일" 열과 그 주차 제목
  var groups = [];
  for (var c = 0; c < hdr.length; c++) {
    if (hdr[c] !== '결과') continue;
    var todoCol = -1;
    for (var k = c - 1; k >= 0 && k >= c - 3; k--) {
      if (hdr[k] === '할일' || hdr[k] === '한일') { todoCol = k; break; }
    }
    var label = '';
    for (var k2 = c; k2 >= 0; k2--) {
      var w = String(weekRow[k2] || '').trim();
      if (w.indexOf('주차') !== -1) { label = w; break; }
    }
    var wk = parseWeekLabel_(label);
    if (!wk) continue;
    groups.push({ resultCol: c, todoCol: todoCol, label: label, month: wk.month, week: wk.week });
  }

  var visits = [];
  var estimated = 0, todoOnly = 0, statusOnly = 0;
  for (var r = hdrIdx + 1; r < values.length; r++) {
    var row = values[r];
    var accName = String(row[colName] || '').trim();
    var accCode = normalizeCode_(row[colCode]) || LEGACY_CODE_FIX[owner + '|' + accName] || (codeLookup || {})[owner + '|' + accName] || '';
    if (!accName || !accCode) continue;

    groups.forEach(function (g) {
      var resText = String(row[g.resultCol] || '').trim();
      var todoText = g.todoCol >= 0 ? String(row[g.todoCol] || '').trim() : '';
      if (!resText || resText === '-') { if (todoText) todoOnly++; return; }
      if (isStatusOnly_(resText)) { statusOnly++; return; }

      var resEntries = splitEntries_(resText);
      var todoEntries = todoText ? splitEntries_(todoText) : [];

      resEntries.forEach(function (re) {
        var todo = '';
        if (resEntries.length === 1 && todoEntries.length === 1) {
          todo = todoEntries[0].text;
        } else if (re.day) {
          var hit = todoEntries.filter(function (t) { return t.day === re.day; });
          todo = hit.map(function (t) { return t.text; }).join(' / ');
        }
        var d = resolveDate_(year, g.month, g.week, re.day);
        if (d.estimated) estimated++;
        var visitor = owner;
        for (var a = 0; a < authors.length; a++) {
          var to = authors[a].to;
          if (d.date.slice(0, to.length) <= to) { visitor = authors[a].name; break; }
        }
        var full = todo + ' ' + re.text;
        visits.push({
          date: d.date,
          visitor: visitor,
          accountCode: accCode,
          accountName: accName,
          products: matchProducts_(full, products).join(', '),
          todo: todo,
          result: re.text,
          companions: detectCompanions_(full).join(', '),
          source: '이관(' + owner + ' 시트 ' + g.label + ')',
          note: d.estimated ? '날짜추정' : ''
        });
      });
    });
  }
  return { visits: visits, estimatedDate: estimated, todoOnly: todoOnly, statusOnly: statusOnly };
}

/** "DCM처", "금주 휴가" 처럼 방문이 아닌 상태 표시 칸 */
function isStatusOnly_(text) {
  var t = String(text).trim();
  return t.length <= 20 && /(DC?M|휴가|공석|폐업)/i.test(t);
}

/** "10월2주차", "2월 3,4주차" → {month:10, week:2} */
function parseWeekLabel_(label) {
  var m = String(label).match(/(\d{1,2})\s*월\s*(\d)/);
  if (!m) return null;
  return { month: Number(m[1]), week: Number(m[2]) };
}

/**
 * 한 칸의 글을 방문 단위로 자르기.
 * 새 방문의 시작: "29일 :", "6일.", "26일;", "12:" 처럼 줄 맨 앞에 일자가 오는 줄
 */
function splitEntries_(text) {
  // 한 줄 안에 "6일 : … , 8일 : …" 처럼 이어 쓴 경우 줄바꿈으로 분리 (단, "5월 9일:" 은 제외)
  var s = String(text).replace(/(?<!월\s*)(?<!\d)(?<=.)(\d{1,2})\s*일\s*([:;])/g, '\n$1일$2');
  var lines = s.split(/\r?\n/);
  var entries = [];
  var re = /^\s*(\d{1,2})\s*(?:일\s*[.:;)\-]?|\s*[:;])\s*/;
  lines.forEach(function (line) {
    if (!line.trim()) return;
    var m = line.match(re);
    var day = m ? Number(m[1]) : 0;
    if (m && day >= 1 && day <= 31) {
      entries.push({ day: day, text: line.slice(m[0].length).trim() });
    } else if (entries.length) {
      entries[entries.length - 1].text += '\n' + line.trim();
    } else {
      entries.push({ day: 0, text: line.trim() });
    }
  });
  entries.forEach(function (e) { e.text = e.text.replace(/[\s,\/]+$/, ''); });
  return entries.filter(function (e) { return e.text; });
}

/** 주차 제목의 월 + 본문의 일자 → yyyy-MM-dd (월 경계 보정) */
function resolveDate_(year, month, week, day) {
  var estimated = false;
  var y = year, m = month;
  if (!day) {
    estimated = true;
    day = Math.min(1 + (week - 1) * 7, 28);
  } else if (week === 1 && day >= 22) {
    m -= 1;                                   // 1주차인데 25일 → 전월
  } else if (week >= 4 && day <= 10) {
    m += 1;                                   // 5주차인데 2일 → 다음 달
  }
  if (m < 1) { m = 12; y -= 1; }
  if (m > 12) { m = 1; y += 1; }
  var last = new Date(y, m, 0).getDate();
  if (day > last) day = last;
  return { date: y + '-' + pad2_(m) + '-' + pad2_(day), estimated: estimated };
}

function matchProducts_(text, products) {
  var t = String(text).toLowerCase();
  var hits = [];
  products.forEach(function (p) {
    var ok = p.keys.some(function (k) { return k && t.indexOf(k) !== -1; });
    if (ok) hits.push(p.name);
  });
  return hits;
}

function detectCompanions_(text) {
  var t = String(text);
  var withWord = /(동행|동도)/.test(t);
  var out = [];
  if (withWord && /CM/i.test(t)) out.push('CM');
  if (withWord && /PM/.test(t)) out.push('PM');
  if (withWord && /소장/.test(t)) out.push('소장');
  return out;
}

function loadProductMatchers_() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEETS.PRODUCT);
  var list = [];
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(function (r) {
      if (!r[0]) return;
      list.push({ name: String(r[0]).trim(), aliases: String(r[1] || '') });
    });
  } else {
    list = DEFAULT_PRODUCTS.map(function (p) { return { name: p[0], aliases: p[1] }; });
  }
  return list.map(function (p) {
    var keys = [p.name].concat(p.aliases.split(',')).map(function (k) { return k.trim().toLowerCase(); }).filter(String);
    return { name: p.name, keys: keys };
  });
}

function normalizeCode_(v) {
  if (v === null || v === undefined || v === '') return '';
  var s = String(v).trim().replace(/\.0+$/, '');
  if (/^\d+$/.test(s)) return s;
  return /^TMP-\d+$/i.test(s) ? s.toUpperCase() : '';
}

/**
 * 기존 개인 시트의 거래처 목록 (setupSheets 가 '거래처' 시트를 채울 때 사용)
 * dcm: "DCM처" 같은 상태 표시가 3번 이상 적힌 거래처
 */
function readLegacyAccounts_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var out = [], seen = {};
  LEGACY_SHEETS.forEach(function (owner) {
    var sh = ss.getSheetByName(owner);
    if (!sh) return;
    var v = sh.getDataRange().getValues();
    var hi = -1;
    for (var i = 0; i < Math.min(v.length, 10); i++) if (v[i].map(String).indexOf('거래처명') !== -1) { hi = i; break; }
    if (hi < 0) return;
    var h = v[hi].map(function (x) { return String(x).trim(); });
    var cN = h.indexOf('거래처명'), cF = h.indexOf('집중품목');
    var cC = h.indexOf('거래처 코드') !== -1 ? h.indexOf('거래처 코드') : h.indexOf('거래처코드');
    for (var r = hi + 1; r < v.length; r++) {
      var name = String(v[r][cN] || '').trim();
      if (!name) continue;
      var code = normalizeCode_(v[r][cC]) || LEGACY_CODE_FIX[owner + '|' + name] || '';
      var key = code || (owner + '|' + name);
      if (seen[key]) continue;
      seen[key] = true;
      var dcmCells = 0;
      for (var c = 0; c < h.length; c++) {
        if (h[c] === '결과' && isStatusOnly_(v[r][c]) && /DC?M/i.test(String(v[r][c]))) dcmCells++;
      }
      out.push({ code: code, name: name, owner: owner, focus: cF >= 0 ? v[r][cF] : '', dcm: dcmCells >= 3,
        extra: (LEGACY_EXTRA_CODES[code] || []).join(', ') });
    }
  });
  return out;
}

/**
 * 9월 평가실적의 황내과의원 중복 행(1,428,746원) 삭제 — 1회 실행용.
 * 거래처코드·담당자·금액이 모두 일치하는 행만 지웁니다.
 */
function removeHwangDuplicate() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('9월 평가실적');
  if (!sh) throw new Error('9월 평가실적 탭이 없습니다.');
  var v = sh.getDataRange().getValues();
  for (var r = v.length - 1; r >= 1; r--) {
    if (normalizeCode_(v[r][3]) === '10008184' && String(v[r][0]).trim() === '정재은' && Math.round(Number(v[r][7])) === 1428746) {
      sh.deleteRow(r + 1);
      Logger.log((r + 1) + '행(황내과의원 1,428,746원)을 삭제했습니다.');
      return;
    }
  }
  Logger.log('삭제할 행을 찾지 못했습니다. (이미 지워졌을 수 있음)');
}

function pad2_(n) { return ('0' + Number(n)).slice(-2); }
