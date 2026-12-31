/**
 * 월드네트웍스 업무관리 서버 (업무관리 프로그램 전용)
 * - 프로그램 화면: https://gayall6713-rgb.github.io/work/
 * - 자료는 구글 드라이브의 '월드네트웍스 업무관리 DB' 시트에 탭별로 저장됩니다. (처음 저장할 때 자동 생성)
 * - 입력은 프로그램 화면에서만 합니다. 시트는 자료 창고(DB) 역할입니다.
 * - 배포: 웹 앱 / 실행: 나 / 액세스: 모든 사용자. 비밀번호가 맞아야만 자료에 접근합니다.
 * - 비밀번호: 처음 로그인할 때 넣은 비밀번호가 업무관리 비밀번호로 정해집니다. 이후에는 프로그램에서 바꿀 수 있습니다.
 */
let API_USER_ = '';
const API_FNS = ['app_erp_load', 'app_erp_save', 'app_erp_info', 'app_imp_info', 'app_imp_run'];

function api_hash_(s) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'wn-work:' + s, Utilities.Charset.UTF_8));
}
function api_out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet() {
  return HtmlService.createHtmlOutput('<p style="font-family:sans-serif">월드네트웍스 업무관리 서버입니다. 프로그램은 <a href="https://gayall6713-rgb.github.io/work/" target="_top">여기</a>에서 여세요.</p>');
}

function doPost(e) {
  let req = {};
  try { req = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (x) { return api_out_({ ok: false, error: '잘못된 요청입니다.' }); }
  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty('API_PASS');
  const pw = String(req.password || '');
  if (req.action === 'status') return api_out_({ ok: true, ready: !!saved });
  if (!saved) {
    if (req.action === 'login') {
      if (pw.length < 6) return api_out_({ ok: false, error: 'SHORT' });
      props.setProperty('API_PASS', api_hash_(pw));
      return api_out_({ ok: true, created: true });
    }
    return api_out_({ ok: false, error: 'NOPASS' });
  }
  if (api_hash_(pw) !== saved) { Utilities.sleep(800); return api_out_({ ok: false, error: 'AUTH' }); }
  if (req.action === 'login') return api_out_({ ok: true });
  if (req.action === 'setPass') {
    const np = String(req.newPassword || '');
    if (np.length < 6) return api_out_({ ok: false, error: '비밀번호는 6자 이상으로 정해 주세요.' });
    props.setProperty('API_PASS', api_hash_(np));
    return api_out_({ ok: true });
  }
  if (API_FNS.indexOf(req.fn) < 0) return api_out_({ ok: false, error: '허용되지 않은 기능입니다.' });
  API_USER_ = String(req.user || '').trim().slice(0, 30) || '이름 없음';
  try {
    const r = globalThis[req.fn].apply(null, Array.isArray(req.args) ? req.args : []);
    return api_out_({ ok: true, result: r === undefined ? null : r });
  } catch (err) {
    return api_out_({ ok: false, error: (err && err.message) || String(err) });
  }
}

/** 처음 한 번 편집기에서 실행해서 권한을 허용하는 함수 (DB 시트도 이때 만들어집니다) */
function setup() { const ss = erp_ss_(); Logger.log('DB 시트: ' + ss.getUrl()); }

/* ───────────── 업무관리 자료 저장소 (DB) ───────────── */
const ERP_TABS = {
  clients: '업무_거래처', sites: '업무_현장', billings: '업무_기성청구', items: '업무_자재품목', moves: '업무_입출고',
  orders: '업무_발주', invoices: '업무_세금계산서', receipts: '업무_현금영수증', vouchers: '업무_전표',
  statements: '업무_거래명세표', rules: '업무_자동분류', accounts: '업무_계정과목', wallets: '업무_통장카드', company: '업무_회사정보',
  cardRules: '업무_카드분류규칙', deductions: '업무_공제여부', freight: '업무_운송료', cardSales: '업무_카드매출',
  ceoDocs: '업무_대표자료', issues: '업무_이슈기록', workers: '업무_외주인력', workerPays: '업무_외주지급'
};
const ERP_LOG = '업무_수정이력';

function erp_ss_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('ERP_DB_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const ss = SpreadsheetApp.create('월드네트웍스 업무관리 DB');
  props.setProperty('ERP_DB_ID', ss.getId());
  ss.getSheets()[0].setName('안내').getRange('A1:A3').setValues([
    ['월드네트웍스 업무관리 프로그램의 자료 창고(DB)입니다.'],
    ['입력과 수정은 업무관리 프로그램 화면에서 해 주세요. 여기서 직접 고치면 프로그램 자료와 어긋날 수 있어요.'],
    ['프로그램 주소: https://gayall6713-rgb.github.io/work/']]);
  return ss;
}

/** 시트 한 칸 → 프로그램 값 */
function erp_val_(v) {
  if (v === '' || v === null) return undefined;
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd');
  if (typeof v === 'string' && (v.charAt(0) === '[' || v.charAt(0) === '{')) { try { return JSON.parse(v); } catch (e) {} }
  return v;
}

/** 프로그램 값 → 시트 한 칸 [값, 표시형식] */
function erp_cell_(v) {
  if (v === undefined || v === null) return ['', '@'];
  if (typeof v === 'number') return [v, '0.########'];
  if (typeof v === 'boolean') return [v, 'General'];
  if (typeof v === 'object') { const s = JSON.stringify(v); return [s.length > 49000 ? '' : s, '@']; }
  return [String(v), '@'];
}

function erp_readTab_(sh) {
  const last = sh.getLastRow(), cols = sh.getLastColumn();
  if (last < 2 || cols < 1) return [];
  const vals = sh.getRange(1, 1, last, cols).getValues();
  const head = vals[0];
  const out = [];
  for (let r = 1; r < vals.length; r++) {
    const o = {}; let any = false;
    for (let c = 0; c < head.length; c++) {
      if (!head[c]) continue;
      const v = erp_val_(vals[r][c]);
      if (v !== undefined) { o[head[c]] = v; any = true; }
    }
    if (any) out.push(o);
  }
  return out;
}

function erp_writeTab_(ss, name, rows) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  sh.clearContents();
  if (!rows.length) return;
  const keys = [];
  rows.forEach(function (o) { Object.keys(o).forEach(function (k) { if (keys.indexOf(k) < 0) keys.push(k); }); });
  const id = keys.indexOf('id'); if (id > 0) { keys.splice(id, 1); keys.unshift('id'); }
  const vals = [keys], fmts = [keys.map(function () { return '@'; })];
  rows.forEach(function (o) {
    const v = [], f = [];
    keys.forEach(function (k) { const c = erp_cell_(o[k]); v.push(c[0]); f.push(c[1]); });
    vals.push(v); fmts.push(f);
  });
  if (sh.getMaxColumns() < keys.length) sh.insertColumnsAfter(sh.getMaxColumns(), keys.length - sh.getMaxColumns());
  const rg = sh.getRange(1, 1, vals.length, keys.length);
  rg.setNumberFormats(fmts);
  rg.setValues(vals);
  sh.getRange(1, 1, 1, keys.length).setFontWeight('bold').setBackground('#e8eef7');
  sh.setFrozenRows(1);
}

/* ───────────── 거래처 공유: 스케줄러에서 보낸 거래처 합치기 ─────────────
 * 스케줄러 서버가 '업무_거래처_수신' 탭에 남긴 줄을 '업무_거래처'에 합칩니다.
 * 사업자번호(없으면 상호)가 같은 거래처가 있으면 빈 칸만 채우고, 없으면 새로 등록합니다.
 */
const ERP_CLIENT_INBOX = '업무_거래처_수신';
const ERP_CIN_F = ['name', 'ceo', 'addr', 'btype', 'bizItem', 'email', 'manager', 'item', 'fileUrl'];
function erp_absorb_(ss) {
  const ib = ss.getSheetByName(ERP_CLIENT_INBOX);
  if (!ib || ib.getLastRow() < 2) return 0;
  const n = ib.getLastRow() - 1, cols = ib.getLastColumn();
  const vals = ib.getRange(1, 1, n + 1, cols).getDisplayValues(), head = vals[0];
  const sh = ss.getSheetByName(ERP_TABS.clients), clients = sh ? erp_readTab_(sh) : [];
  const dg = function (v) { return String(v || '').replace(/\D/g, ''); };
  const nm = function (v) { return String(v || '').replace(/\(주\)|㈜|주식회사|\s/g, ''); };
  let changed = 0, added = 0;
  for (let r = 1; r < vals.length; r++) {
    const o = {}; head.forEach(function (h, c) { const v = String(vals[r][c] || '').trim(); if (h && v) o[h] = v; });
    const k = dg(o.bizno); if (k.length !== 10 && !o.name) continue;
    let c = (k.length === 10 && clients.find(function (x) { return dg(x.bizno) === k; }))
      || (o.name && clients.filter(function (x) { return !dg(x.bizno) && nm(x.name) === nm(o.name); }).length === 1 ? clients.find(function (x) { return !dg(x.bizno) && nm(x.name) === nm(o.name); }) : null);
    if (!c) {
      c = { id: 'c' + new Date().getTime().toString(36) + Math.random().toString(36).slice(2, 6), name: o.name || o.bizno, kind: '매출처(발주처)',
        memo: '스케줄러에서 등록 (' + String(o['받은 시각'] || '').slice(0, 10) + (o['보낸 사람'] ? ', ' + o['보낸 사람'] : '') + ')' };
      clients.push(c); added++;
    }
    let f = 0;
    if (k.length === 10 && !dg(c.bizno)) { c.bizno = o.bizno; f++; }
    ERP_CIN_F.forEach(function (x) { if (o[x] && !String(c[x] === undefined ? '' : c[x]).trim()) { c[x] = o[x]; f++; } });
    if (f) changed++;
  }
  if (changed || added) {
    erp_writeTab_(ss, ERP_TABS.clients, clients); erp_bump_('clients');
    let lg = ss.getSheetByName(ERP_LOG);
    if (!lg) { lg = ss.insertSheet(ERP_LOG); lg.appendRow(['시각', '누가', '저장한 자료']); lg.setFrozenRows(1); }
    lg.appendRow([Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'), '스케줄러', '거래처 새로 ' + added + '곳, 정보 채움 ' + (changed - added) + '곳']);
  }
  if (ib.getMaxRows() <= n + 1) ib.insertRowsAfter(ib.getMaxRows(), 10);
  ib.deleteRows(2, n);   // 읽은 줄만 지움 (그 사이 새로 들어온 줄은 남음)
  return changed;
}
function erp_absorbSafe_(ss) { try { return erp_absorb_(ss); } catch (e) { Logger.log('거래처 합치기 실패: ' + e.message); return 0; } }

/** 프로그램을 열 때: 모든 자료 읽기 */
function app_erp_load() {
  const ss = erp_ss_(), db = {};
  const lk = LockService.getScriptLock();
  if (lk.tryLock(20000)) { try { erp_absorbSafe_(ss); } finally { lk.releaseLock(); } }
  Object.keys(ERP_TABS).forEach(function (k) {
    const sh = ss.getSheetByName(ERP_TABS[k]);
    const rows = sh ? erp_readTab_(sh) : [];
    db[k] = k === 'company' ? (rows[0] || {}) : rows;
  });
  const empty = Object.keys(ERP_TABS).every(function (k) { return k === 'company' ? !Object.keys(db.company).length : !db[k].length; });
  return { db: db, empty: empty, url: ss.getUrl(), at: new Date().getTime(), revs: erp_revs_() };
}

/** 탭별 고친 횟수 (자동입력과 화면 저장이 서로 덮어쓰지 않게) */
function erp_revs_() { const p = PropertiesService.getScriptProperties().getProperties(), r = {}; Object.keys(ERP_TABS).forEach(function (k) { r[k] = Number(p['REV_' + k] || 0); }); return r; }
function erp_bump_(k) { const p = PropertiesService.getScriptProperties(); p.setProperty('REV_' + k, String(Number(p.getProperty('REV_' + k) || 0) + 1)); }

/** 바뀐 묶음만 저장: parts = { clients: [...], company: {...}, ... }, revs = 화면이 마지막으로 받은 고친 횟수 */
function app_erp_save(parts, revs) {
  parts = parts || {};
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    erp_absorbSafe_(erp_ss_());
    if (revs) {
      const cur = erp_revs_(), conflict = Object.keys(parts).filter(function (k) { return ERP_TABS[k] && revs[k] !== undefined && Number(revs[k]) !== cur[k]; });
      if (conflict.length) {
        const ss0 = erp_ss_(), latest = {};
        conflict.forEach(function (k) { const sh = ss0.getSheetByName(ERP_TABS[k]); const rows = sh ? erp_readTab_(sh) : []; latest[k] = k === 'company' ? (rows[0] || {}) : rows; });
        return { conflict: conflict, latest: latest, revs: cur };
      }
    }
    const ss = erp_ss_(), names = [];
    Object.keys(parts).forEach(function (k) {
      if (!ERP_TABS[k]) return;
      const rows = k === 'company' ? [parts[k] || {}] : (Array.isArray(parts[k]) ? parts[k] : []);
      erp_writeTab_(ss, ERP_TABS[k], rows); erp_bump_(k);
      names.push(ERP_TABS[k].replace('업무_', '') + ' ' + (k === 'company' ? 1 : rows.length) + '건');
    });
    if (names.length) {
      let lg = ss.getSheetByName(ERP_LOG);
      if (!lg) { lg = ss.insertSheet(ERP_LOG); lg.appendRow(['시각', '누가', '저장한 자료']); lg.setFrozenRows(1); }
      lg.appendRow([Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'), API_USER_ || '편집기', names.join(', ')]);
    }
    return { at: new Date().getTime(), saved: names.length, revs: erp_revs_() };
  } finally { lock.releaseLock(); }
}

function app_erp_info() { const ss = erp_ss_(); return { url: ss.getUrl(), name: ss.getName() }; }
/* ───────────── 자료 자동입력 (회계장부 '자료 자동입력'을 옮김) ─────────────
 * 구글 드라이브 '회계자료 넣는 곳' 폴더(하위 날짜 폴더 포함)의
 * 국민은행·농협 통장 / 홈택스 세금계산서·현금영수증 / 국민카드 승인내역 / 화물 사이트(24시콜·원콜) 운송료 파일을
 * 업무관리 DB에 자동으로 넣습니다. 매일 오전 9시 + 프로그램의 [지금 가져오기].
 * 이미 있는 거래는 건너뜁니다. 한 번 처리한 파일은 '업무_자동입력기록'에 남고 다시 읽지 않습니다.
 */
const IMP = { INBOX_NAME: '회계자료 넣는 곳', LOG: '업무_자동입력기록', RUN_HOUR: 9 };

/** 편집기에서 한 번 실행: 권한 허용 + 매일 9시 예약 + 지금 폴더에 있는 파일은 '이미 옮김'으로 표시 */
function 자동입력_설치() {
  const folder = imp2_inbox_();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'imp2_run') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('imp2_run').timeBased().everyDays(1).atHour(IMP.RUN_HOUR).nearMinute(10).inTimezone('Asia/Seoul').create();
  const ss = erp_ss_(), log = imp2_log_(ss), done = imp2_doneIds_(log);
  let n = 0;
  imp2_walk_(folder, '', function (f, path) {
    if (done[f.getId()]) return;
    log.appendRow([new Date(), f.getName(), path || '(바로 아래)', '-', 0, 0, '완료 — 회계장부에서 옮긴 자료에 이미 들어 있음', f.getId()]); n++;
  });
  Logger.log('설치 완료. 폴더: ' + folder.getUrl() + ' / 이미 옮긴 파일 ' + n + '개 표시');
}

function app_imp_info() {
  const f = imp2_inbox_(), ss = erp_ss_(), log = imp2_log_(ss), n = log.getLastRow();
  const rows = n > 1 ? log.getRange(Math.max(2, n - 29), 1, Math.min(30, n - 1), 7).getValues() : [];
  return { folder: f.getUrl(), folderName: f.getName(),
    log: rows.reverse().map(function (r) { return { at: r[0] instanceof Date ? Utilities.formatDate(r[0], 'Asia/Seoul', 'yyyy-MM-dd HH:mm') : String(r[0]), file: r[1], kind: r[3], added: r[4], dup: r[5], result: r[6] }; }),
    trigger: ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'imp2_run'; }) };
}
function app_imp_run() { return imp2_run(); }

function imp2_run() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return { files: 0, msg: '다른 작업 중이라 잠시 뒤에 다시 해 주세요' };
  const sum = { files: 0, bank: 0, tax: 0, cash: 0, card: 0, freight: 0, dup: 0, errors: 0 };
  try {
    const ss = erp_ss_(), log = imp2_log_(ss), done = imp2_doneIds_(log), jobs = [];
    imp2_walk_(imp2_inbox_(), '', function (file, path) { if (!done[file.getId()]) jobs.push({ file: file, path: path }); });
    if (!jobs.length) return sum;
    const D = imp2_loadDb_(ss);
    jobs.forEach(function (j) { try { j.rows = imp2_readTable_(j.file); j.kind = imp2_detect_(j.rows); } catch (e) { j.err = e.message; } });
    const order = { bank: 1, freight: 2, tax: 3, cash: 4, card: 5 };
    jobs.sort(function (a, b) { return ((order[a.kind] || 9) - (order[b.kind] || 9)) || (a.file.getDateCreated() - b.file.getDateCreated()); });
    jobs.forEach(function (j) {
      let res = { added: 0, dup: 0, memo: '' }, label = '-';
      try {
        if (j.err) throw new Error(j.err);
        if (j.kind === 'bank') { label = '통장 거래내역'; res = imp2_bank_(D, j.rows); sum.bank += res.added; }
        else if (j.kind === 'tax') { label = '홈택스 세금계산서'; res = imp2_tax_(D, j.rows, j.file.getName()); sum.tax += res.added; }
        else if (j.kind === 'cashform') { label = '현금영수증 일괄발급 양식'; res = { added: 0, dup: 0, memo: '발급 전 업로드 양식이라 넣지 않았어요. 홈택스에서 발급한 뒤 내려받은 검증발급내역·발급결과 파일을 넣어 주세요' }; }
        else if (j.kind === 'cash') { label = '홈택스 현금영수증'; res = imp2_cash_(D, j.rows, j.file.getName()); sum.cash += res.added; }
        else if (j.kind === 'card') { label = '국민카드 승인내역'; res = imp2_card_(D, j.rows); sum.card += res.added; }
        else if (j.kind === 'freight') { label = '화물 운송료 지급내역'; res = imp2_freight_(D, j.rows, j.file.getName()); sum.freight += res.added; }
        else throw new Error('어떤 자료인지 알아보지 못했습니다 (국민·농협 통장 · 홈택스 세금계산서 · 현금영수증 · 국민카드 승인내역 · 화물 운송료만 지원)');
        sum.dup += res.dup; sum.files++;
        log.appendRow([new Date(), j.file.getName(), j.path || '(바로 아래)', label, res.added, res.dup, '완료' + (res.memo ? ' — ' + res.memo : ''), j.file.getId()]);
      } catch (e) {
        sum.errors++;
        log.appendRow([new Date(), j.file.getName(), j.path || '(바로 아래)', label, 0, 0, '오류 — ' + e.message + ' (다음에 다시 시도)', j.file.getId()]);
      }
    });
    imp2_saveDb_(ss, D);
    return sum;
  } finally { lock.releaseLock(); }
}

/* ── DB 읽고 쓰기 ── */
function imp2_loadDb_(ss) {
  const D = { dirty: {} };
  ['vouchers', 'invoices', 'freight', 'clients', 'cardRules', 'deductions', 'accounts', 'wallets'].forEach(function (k) {
    const sh = ss.getSheetByName(ERP_TABS[k]); D[k] = sh ? erp_readTab_(sh) : [];
  });
  D.ts = D.vouchers.reduce(function (m, v) { return Math.max(m, Number(v.ts) || 0); }, 0);
  D.seq = 0; D.stamp = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyMMddHHmmss');
  D.byName = {}; D.byBiz = {};
  D.clients.forEach(function (c) { imp2_indexClient_(D, c); });
  return D;
}
function imp2_saveDb_(ss, D) {
  const names = [];
  Object.keys(D.dirty).forEach(function (k) { erp_writeTab_(ss, ERP_TABS[k], D[k]); erp_bump_(k); names.push(ERP_TABS[k].replace('업무_', '') + ' ' + D[k].length + '건'); });
  if (names.length) {
    let lg = ss.getSheetByName(ERP_LOG);
    if (!lg) { lg = ss.insertSheet(ERP_LOG); lg.appendRow(['시각', '누가', '저장한 자료']); lg.setFrozenRows(1); }
    lg.appendRow([Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'), '자료 자동입력', names.join(', ')]);
  }
}
function imp2_id_(D, p) { D.seq++; return p + D.stamp + ('000' + D.seq).slice(-4); }
function imp2_indexClient_(D, c) {
  if (c.name && !D.byName[c.name]) D.byName[c.name] = c;
  const b = String(c.bizno || '').replace(/\D/g, ''); if (b.length === 10 && !D.byBiz[b]) D.byBiz[b] = c;
}
function imp2_client_(D, name, bizno, kind, item, date, extra) {
  name = String(name || '').trim();
  const b = String(bizno || '').replace(/\D/g, '');
  let c = (b.length === 10 && D.byBiz[b]) || (name && D.byName[name]) || null;
  if (!c) {
    if (!name) return null;
    c = { id: imp2_id_(D, 'c'), name: name, kind: kind === '매출' ? '매출처(발주처)' : '매입처(협력·자재)', bizno: b.length === 10 ? imp2_bizno_(b) : '', item: item || '', since: date || '', memo: '자동 등록' };
    D.clients.push(c); imp2_indexClient_(D, c); D.dirty.clients = 1;
  }
  // 홈택스 파일에 있는 대표자·주소·이메일·사업자번호는 빈 칸만 채움 (이미 적힌 내용은 그대로)
  const add = Object.assign({ bizno: b.length === 10 ? imp2_bizno_(b) : '' }, extra || {});
  Object.keys(add).forEach(function (k) { const v = String(add[k] || '').trim(); if (v && !String(c[k] || '').trim()) { c[k] = v; D.dirty.clients = 1; } });
  return c;
}

/* ── 국민은행·농협 통장 → 전표 ── */
function imp2_bank_(D, rows) {
  const hi = imp2_findHeader_(rows, [['잔액'], ['거래일', '일자', '일시']]), h = rows[hi];
  const c = {
    date: imp2_col_(h, ['거래일시', '거래일자', '거래일', '일시', '일자']), jeok: imp2_col_(h, ['적요', '거래내용']),
    name: imp2_col_(h, ['거래기록사항', '보낸분/받는분', '보낸분', '받는분', '의뢰인', '수취인', '기재내용', '내용'], ['적요', '메모']),
    memo: imp2_col_(h, ['송금메모', '메모']), out: imp2_col_(h, ['출금액', '찾으신금액', '출금']), inn: imp2_col_(h, ['입금액', '맡기신금액', '입금']),
    amt: imp2_col_(h, ['거래금액']), kind: imp2_col_(h, ['구분'], ['거래처'])
  };
  if (c.date < 0 || ((c.out < 0 || c.inn < 0) && c.amt < 0)) throw new Error('통장 파일의 날짜·입금·출금 칸을 찾지 못했습니다');
  const bank = imp2_bankName_(rows, hi);
  // 학습: 통장 표기 → 거래처 이름·계정과목, 중복 확인 풀
  const nameMap = {}, acctMap = {}, pool = {};
  D.vouchers.forEach(function (v) {
    if (v.wallet === '법인카드') return;
    const vend = String(v.cname || '').trim(), raw = ((String(v.memo || '').match(/통장 표기:\s*([^/]+)/) || [])[1] || vend).trim();
    const dir = v.type === '입금' ? 'in' : 'out';
    if (vend) { nameMap[imp2_norm_(raw)] = vend; nameMap[imp2_norm_(vend)] = vend; }
    if (v.account && !/확인 필요/.test(v.account)) { acctMap[dir + '|' + imp2_norm_(raw)] = v.account; acctMap[dir + '|' + imp2_norm_(vend)] = v.account; }
    const k = v.date + '|' + (dir === 'in' ? Number(v.amount) : 0) + '|' + (dir === 'out' ? Number(v.amount) : 0) + '|' + (v.wallet || '');
    (pool[k] = pool[k] || []).push({ names: [imp2_norm_(raw), imp2_norm_(vend)], used: false });
  });
  const proof = {}; D.invoices.forEach(function (i) { if (i.cname) proof[imp2_norm_(i.cname) + '|' + (Number(i.total) || (Number(i.supply) + Number(i.vat)))] = i.doc || '세금계산서'; });
  let added = 0, dup = 0;
  for (let i = hi + 1; i < rows.length; i++) {
    const r = rows[i], d = imp2_date_(r[c.date]); if (!d) continue;
    let inn, outAmt;
    if (c.inn >= 0 && c.out >= 0) { inn = imp2_num_(r[c.inn]); outAmt = imp2_num_(r[c.out]); }
    else { const a = imp2_num_(r[c.amt]), kd = String(r[c.kind] || ''); inn = /입금/.test(kd) ? a : 0; outAmt = /입금/.test(kd) ? 0 : a; }
    if (!inn && !outAmt) continue;
    const raw = String(c.name >= 0 ? r[c.name] : '').trim(), jeok = String(c.jeok >= 0 ? r[c.jeok] : '').trim(), memo = String(c.memo >= 0 ? r[c.memo] : '').trim();
    const nr = imp2_norm_(raw), dir = inn > 0 ? 'in' : 'out', vend = nameMap[nr] || raw || '(표시 없음)';
    const cand = pool[d + '|' + inn + '|' + outAmt + '|' + bank] || [];
    const hit = cand.filter(function (x) { return !x.used && (x.names.indexOf(nr) >= 0 || x.names.indexOf(imp2_norm_(vend)) >= 0); })[0] || cand.filter(function (x) { return !x.used; })[0];
    if (hit) { hit.used = true; dup++; continue; }
    const notes = [];
    let acct = acctMap[dir + '|' + nr] || acctMap[dir + '|' + imp2_norm_(vend)] || '';
    if (!acct) { if (dir === 'in') { acct = '공사대금'; notes.push('개인 고객 입금 추정 — 확인'); } else { acct = '계정과목 확인 필요'; notes.push('계정과목 확인 필요'); } }
    if (raw && vend !== raw) notes.push('통장 표기: ' + raw);
    const amount = inn || outAmt, cl = D.byName[vend];
    D.vouchers.push(imp2_clean_({ id: imp2_id_(D, 'v'), ts: ++D.ts, date: d, type: dir === 'in' ? '입금' : '출금', account: acct, wallet: bank,
      client: cl ? cl.id : '', cname: vend, desc: (memo && imp2_norm_(memo) !== nr) ? memo : jeok, amount: amount,
      method: /현금/.test(jeok) ? '현금' : '계좌이체', evid: proof[imp2_norm_(vend) + '|' + amount] || proof[nr + '|' + amount] || '',
      memo: notes.join(' / '), src: '통장', auto: 1 }));
    added++;
  }
  if (added) D.dirty.vouchers = 1;
  imp2_bankReal_(D, bank, rows, hi, c);
  return { added: added, dup: dup, memo: bank };
}
/* 통장 파일의 마지막 거래 뒤 잔액을 통장 목록에 적어 둠 (realBal 실제 잔액, realAt 그 거래 일시) — 홈 '은행별 현재 잔액'. 더 예전 파일이면 그대로 둠 */
function imp2_bankReal_(D, bank, rows, hi, c) {
  const h = rows[hi], cb = imp2_col_(h, ['거래후잔액', '잔액']), ct = imp2_col_(h, ['거래시간']), w = (D.wallets || []).filter(function (x) { return x.name === bank; })[0];
  if (cb < 0 || !w) return;
  const L = [];
  for (let i = hi + 1; i < rows.length; i++) {
    const r = rows[i], d = imp2_date_(r[c.date]); if (!d || String(r[cb] == null ? '' : r[cb]).trim() === '') continue;
    const tv = ct >= 0 ? r[ct] : r[c.date];
    const t = tv instanceof Date ? Utilities.formatDate(tv, 'Asia/Seoul', 'HH:mm:ss') : ((String(tv || '').match(/\d{1,2}:\d{2}(:\d{2})?/) || [''])[0]);
    L.push({ at: (d + ' ' + (t.length === 4 || t.length === 7 ? '0' + t : t)).trim(), bal: imp2_num_(r[cb]) });
  }
  if (!L.length) return;
  const a = L[0], z = L[L.length - 1], last = a.at >= z.at ? a : z;   // 은행 파일은 최근 거래가 위 (반대 순서도 처리)
  if (String(w.realAt || '') > last.at) return;
  if (w.realAt === last.at && Number(w.realBal) === last.bal) return;
  w.realBal = last.bal; w.realAt = last.at; D.dirty.wallets = 1;
}
function imp2_bankName_(rows, hi) {
  const h = rows[hi].map(imp2_h_).join('|');
  if (h.indexOf('거래기록사항') < 0) return '국민은행';
  const top = rows.slice(0, hi).map(function (r) { return r.join(' '); }).join(' '), m = top.match(/(\d{3,4})-(\d{4})-(\d{4})-(\d{2})/);
  return m ? '농협 ' + m[3] + '-' + m[4] : '농협';
}

/* ── 홈택스 세금계산서 → 세금계산서 ── */
function imp2_tax_(D, rows, fileName) {
  const hi = imp2_findHeader_(rows, [['승인번호'], ['등록번호']]), h = rows[hi], regs = [];
  h.forEach(function (v, i) { if (/등록번호/.test(imp2_h_(v)) && !/종사업장/.test(imp2_h_(v))) regs.push(i); });
  if (regs.length < 2) throw new Error('공급자·공급받는자 등록번호 칸을 찾지 못했습니다');
  const c = { date: imp2_col_(h, ['작성일자', '작성일', '발급일자']), appr: imp2_col_(h, ['승인번호']), sReg: regs[0], bReg: regs[1],
    sName: imp2_colAfter_(h, ['상호'], regs[0]), bName: imp2_colAfter_(h, ['상호'], regs[1]), total: imp2_col_(h, ['합계금액', '합계']),
    supply: imp2_col_(h, ['공급가액'], ['품목']), vat: imp2_col_(h, ['세액'], ['품목']), item: imp2_col_(h, ['품목명']), cls: imp2_col_(h, ['계산서분류', '분류']),
    sCeo: imp2_colAfter_(h, ['대표자'], regs[0]), bCeo: imp2_colAfter_(h, ['대표자'], regs[1]), sAddr: imp2_colAfter_(h, ['주소'], regs[0]), bAddr: imp2_colAfter_(h, ['주소'], regs[1]),
    sMail: imp2_col_(h, ['공급자이메일']), bMail: imp2_col_(h, ['공급받는자이메일1', '공급받는자이메일']) };
  if (c.sCeo > regs[1]) c.sCeo = -1; if (c.sAddr > regs[1]) c.sAddr = -1;
  const props = PropertiesService.getScriptProperties();
  let ours = String(props.getProperty('IMP_OUR_BIZNO') || '').replace(/\D/g, '');
  const data = rows.slice(hi + 1).filter(function (r) { return String(r[c.appr] || '').trim(); });
  const title = rows.slice(0, hi).map(function (r) { return r.join(' '); }).join(' ') + ' ' + (fileName || '');
  if (!ours && data.length && /매출/.test(title)) ours = String(data[0][c.sReg]).replace(/\D/g, '');
  if (!ours && data.length && /매입/.test(title)) ours = String(data[0][c.bReg]).replace(/\D/g, '');
  if (!ours) {
    const cnt = {}; data.forEach(function (r) { [r[c.sReg], r[c.bReg]].forEach(function (v) { v = String(v).replace(/\D/g, ''); if (v) cnt[v] = (cnt[v] || 0) + 1; }); });
    const top = Object.keys(cnt).sort(function (a, b) { return cnt[b] - cnt[a]; });
    if (!top.length || (top.length > 1 && cnt[top[0]] === cnt[top[1]])) throw new Error('우리 회사 사업자번호를 알아내지 못했습니다');
    ours = top[0];
  }
  props.setProperty('IMP_OUR_BIZNO', ours);
  const seen = imp2_seenAppr_(D); let added = 0, dup = 0;
  data.forEach(function (r) {
    const appr = String(r[c.appr]).trim(); if (seen[appr]) { dup++; return; } seen[appr] = 1;
    const sale = String(r[c.sReg]).replace(/\D/g, '') === ours, cls = c.cls >= 0 ? String(r[c.cls]) : '';
    const supply = imp2_num_(r[c.supply]), vat = imp2_num_(r[c.vat]), total = c.total >= 0 ? imp2_num_(r[c.total]) : supply + vat;
    const name = String(r[sale ? c.bName : c.sName] || '').trim(), reg = imp2_bizno_(r[sale ? c.bReg : c.sReg]);
    const item = c.item >= 0 ? String(r[c.item] || '').trim() : '', d = imp2_date_(r[c.date]);
    const g = function (i) { return i >= 0 ? String(r[i] || '').trim() : ''; };
    const cl = imp2_client_(D, name, reg, sale ? '매출' : '매입', item, d,
      sale ? { ceo: g(c.bCeo), addr: g(c.bAddr), email: g(c.bMail) } : { ceo: g(c.sCeo), addr: g(c.sAddr), email: g(c.sMail) });
    D.invoices.push(imp2_clean_({ id: imp2_id_(D, 'i'), kind: sale ? '매출' : '매입', doc: (cls && !/세금/.test(cls) && /계산서/.test(cls)) ? '계산서' : '세금계산서',
      date: d, client: cl ? cl.id : '', cname: name, desc: item, supply: supply, vat: vat, total: total, idno: reg, approval: appr, nts: true, auto: 1 }));
    added++;
  });
  if (added) D.dirty.invoices = 1;
  return { added: added, dup: dup, memo: '' };
}

/* ── 홈택스 현금영수증 → 세금계산서(증빙종류 현금영수증) ── */
function imp2_cash_(D, rows, fileName) {
  const hi = imp2_findHeader_(rows, [['승인번호'], ['총금액', '합계', '거래금액', '공급가액']]), h = rows[hi];
  const c = { date: imp2_col_(h, ['거래일시', '매출일시', '매입일시', '거래일자', '발행일자', '일시', '일자']), appr: imp2_col_(h, ['승인번호']),
    name: imp2_col_(h, ['가맹점명', '상호']), biz: imp2_col_(h, ['가맹점사업자', '사업자등록번호', '사업자번호']), id4: imp2_col_(h, ['신분확인', '뒷4자리', '식별']),
    supply: imp2_col_(h, ['공급가액']), vat: imp2_col_(h, ['부가세', '세액']), total: imp2_col_(h, ['총금액', '합계', '거래금액']),
    cancel: imp2_col_(h, ['거래구분', '승인구분']), use: imp2_col_(h, ['용도']), deduct: imp2_col_(h, ['공제여부', '공제'], ['용도']),
    item: imp2_col_(h, ['업종', '품목']), memo: imp2_col_(h, ['메모', '비고']), phone: imp2_col_(h, ['발급수단']), result: imp2_col_(h, ['발급결과', '검증결과', '처리결과']) };
  const title = rows.slice(0, hi).map(function (r) { return r.join(' '); }).join(' ') + ' ' + fileName;
  const sale = /매출/.test(title) ? true : /매입/.test(title) ? false : c.name < 0;
  const seen = imp2_seenAppr_(D), deposits = {};
  if (sale) D.vouchers.forEach(function (v) { if (v.type === '입금' && v.wallet !== '법인카드') { const k = v.date + '|' + Number(v.amount); (deposits[k] = deposits[k] || []).push(v.cname || ''); } });
  let added = 0, dup = 0;
  rows.slice(hi + 1).forEach(function (r) {
    const appr = String(r[c.appr] || '').trim(); if (!appr) return;
    if (c.result >= 0 && /실패|오류/.test(String(r[c.result]))) return;   // 발급 실패·검증 오류 줄은 안 넣음
    const cancel = c.cancel >= 0 && /취소/.test(String(r[c.cancel])), key = appr + (cancel ? '-취소' : '');
    if (seen[key]) { dup++; return; } seen[key] = 1;
    const sg = cancel ? -1 : 1, total = Math.abs(imp2_num_(r[c.total])), vat = c.vat >= 0 ? Math.abs(imp2_num_(r[c.vat])) : Math.round(total / 11);
    const supply = c.supply >= 0 ? Math.abs(imp2_num_(r[c.supply])) : total - vat, d = imp2_date_(r[c.date]);
    let vend = '', id = '', site = '', item = '', mname = '', mm = null; const notes = [];
    if (sale) {
      id = c.id4 >= 0 && r[c.id4] ? '뒷4자리 ' + String(r[c.id4]).trim() : '';
      if (c.use >= 0 && String(r[c.use]).trim() !== '') notes.push(/지출|^1$/.test(String(r[c.use]).trim()) ? '지출증빙용' : '소비자소득공제용');
      if (!id && c.phone >= 0 && r[c.phone]) {   // 전체 번호가 있으면 그대로, 가려진 번호(010****1234)는 가려진 대로
        const raw = String(r[c.phone]).trim(); let ph = raw.replace(/\D/g, ''); if (ph.length === 10 && ph.charAt(0) === '1') ph = '0' + ph;
        if (/\*/.test(raw)) id = raw; else if (/^01\d{9}$/.test(ph)) id = ph.slice(0, 3) + '-' + ph.slice(3, 7) + '-' + ph.slice(7); else if (ph.length >= 8) id = ph; }
      mm = c.memo >= 0 ? imp2_crMemo_(r[c.memo]) : null;
      if (mm && (mm.name || mm.addr || mm.desc)) {
        mname = mm.name; site = mm.site || mm.addr; item = mm.desc;
        if (mm.more) notes.push('같이 적힌 이름: ' + mm.more); if (mm.note) notes.push(mm.note);
      }
      const who = deposits[d + '|' + total];
      if (mname) { vend = mname; notes.push('이름·현장은 영수증 메모에서'); }
      else if (who && who.length === 1) { vend = who[0]; notes.push('이름은 같은 날 같은 금액 통장 입금으로 추정 — 확인 필요'); }
      else { vend = '(개인 — 이름 입력)'; notes.push(who ? '같은 날 같은 금액 입금이 여러 건 — 확인 필요' : '같은 금액 입금 확인 안 됨'); }
    } else {
      vend = c.name >= 0 ? String(r[c.name] || '').trim() : ''; id = c.biz >= 0 ? imp2_bizno_(r[c.biz]) : '';
      if (c.deduct >= 0 && r[c.deduct]) notes.push(/불/.test(r[c.deduct]) ? '불공제' : '공제');
      item = c.item >= 0 ? String(r[c.item] || '').trim() : '';
    }
    if (cancel) notes.push('취소 거래');
    const tel = /^01\d-\d{3,4}-\d{4}$/.test(id) ? id : '';
    const cl = (!sale || mname) ? imp2_client_(D, vend, sale ? '' : id, sale ? '매출' : '매입', sale ? '' : item, d, sale ? { tel: tel, addr: mm ? mm.addr : '' } : null) : D.byName[vend];
    D.invoices.push(imp2_clean_({ id: imp2_id_(D, 'i'), kind: sale ? '매출' : '매입', doc: '현금영수증', date: d, client: cl ? cl.id : '', cname: vend, place: site,
      desc: item, supply: sg * supply, vat: sg * vat, total: sg * total, idno: id, approval: key, nts: true, memo: notes.join(' / '), auto: 1 }));
    added++;
  });
  if (added) D.dirty.invoices = 1;
  return { added: added, dup: dup, memo: sale ? '매출' : '매입' };
}

/* 현금영수증 메모 '이름/같이 적힌 이름/주소 잔금_현장명' 나누기 (화면 crpMemo와 같은 방식) */
const IMP2_CO = /주식회사|유한회사|\(주\)|㈜|\(유\)|법인|협회|조합|센터|본부|교회|성당|학교|학원|병원|의원|약국|상사|산업|건설|종합|창호|샷시|유리|하우징|인테리어|디자인|스튜디오|시스템|테크|과학|연구소|마트|은행|카드|공사|사무소|사무실|물류|화물|상회|목재|철물|알미늄|알루미늄|윈|홀딩스|코리아|커머스|파티룸|스터디|아카데미/;
function imp2_crMemo_(memo) {
  memo = String(memo == null ? '' : memo).trim();
  const PAY = /^(잔금|계약금|중도금|선금|선수금|추가금|추가|입금)$/;
  const addrLike = function (s) { return /^(서울|경기|인천|부산|대구|광주|대전|울산|세종|강원|충북|충남|충청|전북|전남|전라|경북|경남|경상|제주)/.test(s) || (/\d/.test(s) && /(시|도|구|군|동|읍|면|리|로|길|아파트|빌라|타워|오피스텔|호|층)/.test(s)); };
  const up = memo.indexOf('_'), site = up >= 0 ? memo.slice(up + 1).trim() : '', pre = up >= 0 ? memo.slice(0, up) : memo;
  const names = [], other = [], notes = []; let addr = '';
  pre.split('/').map(function (x) { return x.trim(); }).filter(Boolean).forEach(function (x) {
    if (PAY.test(x)) notes.push(x);
    else if (!addr && /^[가-힣]{2,4}$/.test(x) && !IMP2_CO.test(x)) names.push(x);
    else if (!addr && addrLike(x)) addr = x;
    else if (!names.length && !addr && x.length <= 20) names.push(x);
    else other.push(x);
  });
  const m = addr.match(/\s+(잔금|계약금|중도금|선금|추가금|추가)\s*$/);
  if (m) { notes.push(m[1]); addr = addr.slice(0, m.index).trim(); }
  addr = addr.replace(/입금\s*\)?\s*$/, '').trim();
  if ((addr.match(/\)/g) || []).length > (addr.match(/\(/g) || []).length) addr = addr.replace(/\)\s*$/, '').trim();
  return { name: names[0] || '', more: names.slice(1).join(', '), addr: addr, site: site, desc: other.join(', '), note: notes.join(', ') };
}

/* ── 국민카드 승인내역 → 전표(법인카드), 분류 규칙으로 계정과목·공제여부 ── */
function imp2_card_(D, rows) {
  const hi = imp2_findHeader_(rows, [['승인일'], ['가맹점명'], ['승인금액']]), h = rows[hi];
  const c = { date: imp2_col_(h, ['승인일자', '승인일'], ['시간']), shop: imp2_col_(h, ['가맹점명']), ind: imp2_col_(h, ['업종']),
    amt: imp2_col_(h, ['승인금액', '이용금액']), vat: imp2_col_(h, ['부가세', '세액']), card: imp2_col_(h, ['카드번호']),
    biz: imp2_col_(h, ['가맹점사업자등록번호', '사업자번호', '사업자등록번호']), st: imp2_col_(h, ['상태'], ['가맹점', '과세']) };
  if (c.date < 0 || c.shop < 0 || c.amt < 0) throw new Error('카드 승인내역의 날짜·가맹점명·승인금액 칸을 찾지 못했습니다');
  const key = function (d, shop, amt, card) { return d + '|' + imp2_norm_(shop) + '|' + Math.round(amt) + '|' + card; }, seen = {};
  D.vouchers.forEach(function (v) {
    if (v.wallet !== '법인카드') return;
    const amt = v.type === '입금' ? -Number(v.amount) : Number(v.amount), k = key(v.date, v.desc, amt, String(v.card || '').replace(/\D/g, '').slice(-4));
    seen[k] = (seen[k] || 0) + 1;
  });
  const rules = D.cardRules.slice().sort(function (a, b) { return Number(a.rank) - Number(b.rank); }), ded = {};
  D.deductions.forEach(function (x) { ded[x.account] = x.deduct; });
  let added = 0, dup = 0, cancels = 0;
  rows.slice(hi + 1).forEach(function (r) {
    const d = imp2_date_(r[c.date]), shop = String(r[c.shop] == null ? '' : r[c.shop]).trim(); if (!d || !shop) return;
    const cancel = c.st >= 0 && /취소/.test(String(r[c.st]));
    let amt = Math.abs(imp2_num_(r[c.amt])), vat = c.vat >= 0 ? Math.abs(imp2_num_(r[c.vat])) : 0;
    if (cancel) { amt = -amt; vat = -vat; }
    const card = c.card >= 0 ? String(r[c.card]).replace(/\D/g, '').slice(-4) : '', k = key(d, shop, amt, card);
    if (seen[k] > 0) { seen[k]--; dup++; return; }
    const ind = c.ind >= 0 ? String(r[c.ind] || '') : '', txt = imp2_norm_(shop + ' ' + ind);
    const rule = rules.filter(function (x) { return x.kw && x.account && txt.indexOf(imp2_norm_(x.kw)) >= 0; })[0];
    const acct = rule ? rule.account : '계정 미지정';
    D.vouchers.push(imp2_clean_({ id: imp2_id_(D, 'v'), ts: ++D.ts, date: d, type: amt >= 0 ? '출금' : '입금', account: acct, wallet: '법인카드',
      desc: shop, amount: Math.abs(amt), supply: amt - vat, vat: vat, deduct: ded[acct] || '불공제', biz: ind, card: card ? '****' + card : '',
      bizno: c.biz >= 0 ? imp2_bizno_(r[c.biz]) : '', memo: cancel ? '승인취소' : (rule && rule.memo ? rule.memo : ''), status: cancel ? '취소' : '정상', src: '법인카드', auto: 1 }));
    if (cancel) cancels++;
    added++;
  });
  if (added) D.dirty.vouchers = 1;
  return { added: added, dup: dup, memo: cancels ? '승인취소 ' + cancels + '건 포함' : '' };
}

/* ── 화물 사이트(24시콜·원콜) 운송료 → 운송료 + 전표(사이트 예치금) ── */
function imp2_freight_(D, rows, name) {
  const site = /원콜/.test(name) ? '원콜' : (/24/.test(name) ? '24시콜' : String(name).replace(/\.[^.]+$/, '').split(/[\s_]+/)[0]);
  let hi = -1, H = null;
  for (let i = 0; i < Math.min(rows.length, 20); i++) { const hs = rows[i].map(imp2_h_); if (hs.indexOf('처리번호') >= 0 || hs.indexOf('차주지급일자') >= 0) { hi = i; H = hs; break; } }
  if (hi < 0) throw new Error('운송료 내역의 머리줄을 찾지 못했습니다');
  const g = function (x, k) { const j = H.indexOf(k); return j < 0 || x[j] == null ? '' : x[j]; }, one = H.indexOf('차주지급일자') >= 0;
  const seen = {}; D.freight.forEach(function (f) { seen[(f.site || '') + '|' + (f.no || f.cargo || '')] = 1; });
  const invBiz = {}; D.invoices.forEach(function (i) { if (i.kind === '매입') invBiz[String(i.idno || '').replace(/\D/g, '')] = i.cname || ''; });
  let added = 0, dup = 0;
  for (let r = hi + 1; r < rows.length; r++) {
    const x = rows[r]; if (!String(x[0] == null ? '' : x[0]).trim()) continue;
    let f;
    if (one) {
      const st = String(g(x, '상태'));
      f = { date: imp2_fdt_(g(x, '차주지급일자'), false), no: '', account: st === '지급완료' ? '운송료정산' : '운송료(' + st + ')', in: 0, out: imp2_num_(g(x, '지급금액')), fee: 0,
        desc: st + '(' + g(x, '차량번호') + ') ' + g(x, '차주명') + ' / ' + g(x, '상차지') + ' → ' + g(x, '하차지'), cargo: String(g(x, '오더일련번호')),
        feeType: '인수증 ' + (g(x, '인수증') || '없음'), bizno: imp2_bizno_(g(x, '차주_사업자번호')), orderDate: imp2_fdt_(g(x, '상차일자'), false), site: site };
    } else {
      f = { date: imp2_fdt_(g(x, '일시'), true), no: String(g(x, '처리번호')), account: String(g(x, '계정과목')), in: imp2_num_(g(x, '입금액')), out: imp2_num_(g(x, '출금액')),
        fee: imp2_num_(g(x, '수수료')), bal: imp2_num_(g(x, '처리후잔고')), desc: String(g(x, '적요')), cargo: String(g(x, '화물번호')), feeType: String(g(x, '요금구분')),
        shared: String(g(x, '공유오더')), bizno: imp2_bizno_(g(x, '사업자번호')), orderDate: imp2_fdt_(g(x, '오더일자'), false), site: site };
    }
    const k = site + '|' + (f.no || f.cargo); if (seen[k]) { dup++; continue; } seen[k] = 1;
    const biz = String(f.bizno || '').replace(/\D/g, ''); f.payee = invBiz[biz] || '';
    f.id = imp2_id_(D, 'f'); D.freight.push(imp2_clean_(f)); added++;
    // 사이트 예치금 전표 (회계장부 거래내역의 24시콜·원콜 줄과 같은 방식)
    const day = String(f.date).slice(0, 10), car = (String(f.desc).match(/\(([^)]+)\)/) || [])[1] || '';
    const base = { date: day, wallet: site, method: '사이트 정산', src: '통장', auto: 1 };
    if (/예치/.test(f.account)) {
      if (f.in) D.vouchers.push(imp2_clean_(Object.assign({ id: imp2_id_(D, 'v'), ts: ++D.ts, type: '입금', account: '계좌간 이체', cname: site, desc: '예치금 충전', amount: f.in, memo: site + ' #' + (f.no || f.cargo) }, base, { method: '계좌이체' })));
    } else if (/산재/.test(f.account)) {
      if (f.in) D.vouchers.push(imp2_clean_(Object.assign({ id: imp2_id_(D, 'v'), ts: ++D.ts, type: '입금', account: '기타수입', cname: '화물차주', desc: '산재보험료 공제' + (car ? '(' + car + ')' : ''), amount: f.in, memo: site + ' #산재 ' + (f.no || f.cargo) }, base)));
    } else if (f.out) {
      const pc = biz.length === 10 ? D.byBiz[biz] : null;
      D.vouchers.push(imp2_clean_(Object.assign({ id: imp2_id_(D, 'v'), ts: ++D.ts, type: '출금', account: '운반비', client: pc ? pc.id : '', cname: f.payee || (pc && pc.name) || '화물차주',
        desc: String(f.desc).split(' ')[0], amount: f.out, evid: f.payee ? '세금계산서' : '', memo: site + ' #' + (f.no || f.cargo) }, base)));
    }
    if (f.fee) D.vouchers.push(imp2_clean_(Object.assign({ id: imp2_id_(D, 'v'), ts: ++D.ts, type: '출금', account: '지급수수료', cname: site, desc: '수수료', amount: f.fee, memo: site + ' #' + (f.no || f.cargo) }, base)));
  }
  if (added) { D.dirty.freight = 1; D.dirty.vouchers = 1; }
  return { added: added, dup: dup, memo: site };
}

/* ── 폴더 · 기록 · 파일 읽기 ── */
function imp2_inbox_() {
  const props = PropertiesService.getScriptProperties(), id = props.getProperty('ERP_INBOX_ID');
  if (id) { try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (e) {} }
  const it = DriveApp.getFoldersByName(IMP.INBOX_NAME);
  while (it.hasNext()) { const f = it.next(); if (!f.isTrashed()) { props.setProperty('ERP_INBOX_ID', f.getId()); return f; } }
  const f = DriveApp.createFolder(IMP.INBOX_NAME); props.setProperty('ERP_INBOX_ID', f.getId()); return f;
}
function imp2_log_(ss) {
  let sh = ss.getSheetByName(IMP.LOG);
  if (!sh) { sh = ss.insertSheet(IMP.LOG); sh.appendRow(['처리 일시', '파일명', '폴더', '자료 종류', '추가 건수', '중복 건너뜀', '결과', '파일ID']); sh.setFrozenRows(1); }
  return sh;
}
function imp2_doneIds_(log) {
  const m = {}, n = log.getLastRow(); if (n < 2) return m;
  log.getRange(2, 7, n - 1, 2).getValues().forEach(function (r) { if (/^완료/.test(r[0])) m[r[1]] = true; });
  return m;
}
function imp2_walk_(folder, path, fn) {
  const files = folder.getFiles(); while (files.hasNext()) fn(files.next(), path);
  const subs = folder.getFolders(); while (subs.hasNext()) { const s = subs.next(); imp2_walk_(s, path ? path + '/' + s.getName() : s.getName(), fn); }
}
function imp2_readTable_(file) {
  const mime = file.getMimeType(), name = file.getName();
  if (mime === MimeType.GOOGLE_SHEETS) return imp2_biggest_(SpreadsheetApp.openById(file.getId()));
  if (/\.csv$|\.txt$/i.test(name) || mime === MimeType.CSV || mime === MimeType.PLAIN_TEXT) {
    const blob = file.getBlob(); let txt = blob.getDataAsString('UTF-8');
    if (txt.indexOf('�') >= 0) txt = blob.getDataAsString('EUC-KR');
    return Utilities.parseCsv(txt.replace(/^﻿/, ''));
  }
  if (/\.xlsx?$|\.xlsm$|\.htm/i.test(name) || /excel|spreadsheet|html/.test(mime)) {
    const tmp = imp2_convert_(file);
    try { return imp2_biggest_(SpreadsheetApp.openById(tmp)); } finally { DriveApp.getFileById(tmp).setTrashed(true); }
  }
  throw new Error('엑셀·CSV 파일이 아닙니다 (' + mime + ')');
}
function imp2_convert_(file) {
  const blob = file.getBlob(), boundary = 'impB' + Date.now(), meta = { name: '_변환임시_' + file.getName(), mimeType: MimeType.GOOGLE_SHEETS };
  const head = '--' + boundary + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + JSON.stringify(meta) + '\r\n--' + boundary + '\r\nContent-Type: ' + (blob.getContentType() || 'application/vnd.ms-excel') + '\r\n\r\n';
  const payload = Utilities.newBlob(head).getBytes().concat(blob.getBytes()).concat(Utilities.newBlob('\r\n--' + boundary + '--').getBytes());
  const res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart', { method: 'post', contentType: 'multipart/related; boundary=' + boundary,
    payload: payload, headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
  if (res.getResponseCode() >= 300) throw new Error('엑셀 변환 실패 (' + res.getResponseCode() + ')');
  return JSON.parse(res.getContentText()).id;
}
function imp2_biggest_(book) {
  const best = book.getSheets().sort(function (a, b) { return b.getLastRow() - a.getLastRow(); })[0];
  if (!best || best.getLastRow() === 0) return [];
  return best.getRange(1, 1, best.getLastRow(), best.getLastColumn()).getDisplayValues();
}
function imp2_detect_(rows) {
  for (let i = 0; i < Math.min(rows.length, 40); i++) {
    const t = rows[i].map(imp2_h_).join('|');
    if (/처리번호/.test(t) && /계정과목/.test(t) && /화물번호/.test(t)) return 'freight';
    if (/차주지급일자/.test(t) && /지급금액/.test(t)) return 'freight';
    if (/잔액/.test(t) && /(입금|맡기신|거래금액)/.test(t) && /(거래일|일자|일시)/.test(t)) return 'bank';
    if (/승인번호/.test(t) && /공급받는자/.test(t)) return 'tax';
    if (/가맹점명/.test(t) && /승인금액/.test(t) && /(카드번호|승인일)/.test(t)) return 'card';
    if (/승인번호/.test(t) && /(총금액|합계|거래금액|공급가액)/.test(t)) return 'cash';
  }
  // 홈택스 현금영수증 '일괄발급 엑셀 업로드 양식' (발급 전 파일, 승인번호 없음) — 넣지 않고 건너뜀
  for (let i = 0; i < Math.min(rows.length, 40); i++) {
    const t = rows[i].map(imp2_h_).join('|');
    if (/엑셀업로드양식\(현금영수증\)|총거래금액을입력하면/.test(t) || (/용도구분/.test(t) && /발급수단번호/.test(t) && !/승인번호/.test(t))) return 'cashform';
  }
  return '';
}
function imp2_seenAppr_(D) { const s = {}; D.invoices.forEach(function (i) { const a = String(i.approval || '').trim(); if (a) s[a] = 1; }); return s; }

/* ── 작은 도우미 ── */
function imp2_clean_(o) { const r = {}; Object.keys(o).forEach(function (k) { if (o[k] !== '' && o[k] !== null && o[k] !== undefined) r[k] = o[k]; }); return r; }
function imp2_h_(v) { return String(v == null ? '' : v).replace(/[\s\r\n]/g, '').replace(/\(원\)/g, ''); }
function imp2_findHeader_(rows, groups) {
  for (let i = 0; i < Math.min(rows.length, 40); i++) {
    const hs = rows[i].map(imp2_h_);
    if (groups.every(function (g) { return hs.some(function (x) { return g.some(function (k) { return x.indexOf(k) >= 0; }); }); })) return i;
  }
  throw new Error('머리글(제목 줄)을 찾지 못했습니다');
}
function imp2_col_(header, kws, excl) {
  const hs = header.map(imp2_h_);
  for (let k = 0; k < kws.length; k++) for (let i = 0; i < hs.length; i++)
    if (hs[i].indexOf(kws[k]) >= 0 && !(excl || []).some(function (x) { return hs[i].indexOf(x) >= 0; })) return i;
  return -1;
}
function imp2_colAfter_(header, kws, start) {
  const hs = header.map(imp2_h_);
  for (let i = start + 1; i < hs.length; i++) if (kws.some(function (k) { return hs[i] === k || hs[i].indexOf(k) === 0; })) return i;
  return -1;
}
function imp2_num_(v) {
  if (typeof v === 'number') return v;
  const s = String(v == null ? '' : v).trim(); if (!s) return 0;
  const neg = /^\(.*\)$/.test(s) || /^-/.test(s), n = Number(s.replace(/[^\d.]/g, ''));
  return isNaN(n) ? 0 : (neg ? -n : n);
}
function imp2_date_(v) {
  let d = null;
  if (v instanceof Date) d = isNaN(v) ? null : v;
  else { const m = String(v == null ? '' : v).trim().match(/^(\d{4})[.\-\/년\s]*(\d{1,2})[.\-\/월\s]*(\d{1,2})/); if (m) { d = new Date(+m[1], +m[2] - 1, +m[3]); if (d.getFullYear() < 2000 || d.getMonth() !== +m[2] - 1) d = null; } }
  return d ? Utilities.formatDate(d, 'Asia/Seoul', 'yyyy-MM-dd') : '';
}
function imp2_fdt_(v, withTime) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Seoul', withTime ? 'yyyy-MM-dd HH:mm' : 'yyyy-MM-dd');
  const s = String(v == null ? '' : v).trim(), p = function (x) { return ('0' + x).slice(-2); };
  if (/^\d{8}$/.test(s)) return s.slice(0, 4) + '-' + s.slice(4, 6) + '-' + s.slice(6);
  const mm = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})(?:\s+(\d{1,2}):(\d{2}))?/);
  if (mm) { const y = mm[3].length === 2 ? '20' + mm[3] : mm[3]; return y + '-' + p(mm[1]) + '-' + p(mm[2]) + (withTime && mm[4] ? ' ' + p(mm[4]) + ':' + mm[5] : ''); }
  return s;
}
function imp2_norm_(s) { return String(s == null ? '' : s).replace(/주식회사|\(주\)|㈜|\s/g, '').toLowerCase(); }
function imp2_bizno_(v) { const d = String(v == null ? '' : v).replace(/\D/g, ''); return d.length === 10 ? d.slice(0, 3) + '-' + d.slice(3, 5) + '-' + d.slice(5) : String(v == null ? '' : v).trim(); }

/* ───────────── 자재·재고 (자재 재고 프로그램 DB '월드네트웍스 재고관리 시트'를 같이 씀) ─────────────
 * 자재 재고 프로그램(worldnetworks_inventory)과 같은 시트·같은 규칙으로 읽고 씁니다.
 * 품목의 '현재재고'를 입출고 때 함께 고치고, 직원 출고는 '직원재고'에도 남기고, '변경기록'에 누가 했는지 남깁니다.
 */
API_FNS.push('app_inv_list', 'app_inv_saveItem', 'app_inv_addLog', 'app_inv_cancelLog');
const INV_DEFAULT_ID = '1oNOcvd1VNHAOft590e73bwtRWtadLJD4r582FmIo1iQ';
function inv_ss_() { return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('INV_SHEET_ID') || INV_DEFAULT_ID); }
function inv_sh_(name) { const sh = inv_ss_().getSheetByName(name); if (!sh) throw new Error("재고관리 시트에 '" + name + "' 탭이 없습니다"); return sh; }
function inv_time_(d) { return Utilities.formatDate(d || new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'); }
function inv_day_(v) { return v instanceof Date ? Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd') : String(v || ''); }
function inv_num_(v) { const n = Number(v); return isFinite(n) ? n : 0; }
function inv_clean_(v, max) { return String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().slice(0, max || 80); }
function inv_id_(p) { return p + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyMMddHHmmss') + Math.floor(Math.random() * 1e4); }
function inv_label_(it) { return [it.name, it.spec, it.color].filter(String).join(' · '); }
function inv_who_() { return inv_clean_((API_USER_ || '업무관리') + ' · 업무관리', 60); }
function inv_audit_(action, detail) { try { inv_sh_('변경기록').appendRow([inv_time_(), API_USER_ || '', '관리자', '업무관리', action, inv_clean_(detail, 300)]); } catch (e) {} }

function inv_items_() {
  const v = inv_sh_('품목').getDataRange().getValues(), out = [];
  for (let r = 1; r < v.length; r++) { const x = v[r]; if (!x[0]) continue;
    out.push({ id: String(x[0]), category: String(x[1] || '기타'), name: String(x[2] || ''), spec: String(x[3] || ''), color: String(x[4] || ''),
      unit: String(x[5] || '개'), minStock: inv_num_(x[6]), stock: inv_num_(x[7]), row: r + 1 }); }
  return out;
}
function inv_logs_() {
  const v = inv_sh_('입출고').getDataRange().getValues(), out = [];
  for (let r = 1; r < v.length; r++) { const x = v[r]; if (!x[0]) continue;
    out.push({ id: String(x[0]), date: inv_day_(x[1]), type: x[2] === '출고' ? 'out' : 'in', itemId: String(x[3]), itemName: String(x[4] || ''), qty: inv_num_(x[5]),
      memo: String(x[6] || ''), at: x[7] instanceof Date ? inv_time_(x[7]) : String(x[7] || ''), device: String(x[8] || ''), price: inv_num_(x[9]),
      amount: x[10] !== '' && x[10] != null ? inv_num_(x[10]) : Math.round(inv_num_(x[5]) * inv_num_(x[9])), row: r + 1 }); }
  return out;
}
function inv_emps_() {
  const v = inv_sh_('직원').getDataRange().getValues(), out = [];
  for (let r = 1; r < v.length; r++) { const x = v[r]; if (!x[0]) continue; out.push({ id: String(x[0]), name: String(x[1] || ''), phone: String(x[2] || '') }); }
  return out;
}
const INV_ET = { '입고': 'in', '사용': 'use', '반납': 'return' };
function inv_elogs_() {
  const v = inv_sh_('직원재고').getDataRange().getValues(), out = [];
  for (let r = 1; r < v.length; r++) { const x = v[r]; if (!x[0]) continue;
    out.push({ id: String(x[0]), date: inv_day_(x[1]), type: INV_ET[x[2]] || 'use', empId: String(x[3]), empName: String(x[4] || ''), itemId: String(x[5]),
      itemName: String(x[6] || ''), qty: inv_num_(x[7]), memo: String(x[8] || ''), link: String(x[9] || ''), row: r + 1 }); }
  return out;
}
function inv_empBal_(elogs) {
  const m = {};
  elogs.forEach(function (l) {
    const k = l.empId + '|' + l.itemId, b = m[k] || (m[k] = { empId: l.empId, empName: l.empName, itemId: l.itemId, itemName: l.itemName, inQty: 0, used: 0, returned: 0, bal: 0 });
    if (l.type === 'in') b.inQty += l.qty; else if (l.type === 'return') b.returned += l.qty; else b.used += l.qty;
    b.bal = b.inQty - b.used - b.returned;
  });
  return Object.keys(m).map(function (k) { return m[k]; });
}

function app_inv_list() {
  const items = inv_items_().map(function (i) { delete i.row; return i; });
  const logs = inv_logs_().sort(function (a, b) { return b.row - a.row; }).slice(0, 1000).map(function (l) { delete l.row; return l; });
  const elogs = inv_elogs_();
  return { items: items, logs: logs, emps: inv_emps_(), empStock: inv_empBal_(elogs), empLogs: elogs.sort(function (a, b) { return b.row - a.row; }).slice(0, 500).map(function (l) { delete l.row; return l; }),
    sheetUrl: inv_ss_().getUrl() };
}

function app_inv_saveItem(it) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = inv_sh_('품목');
    const d = { category: inv_clean_(it.category, 10) || '기타', name: inv_clean_(it.name, 40), spec: inv_clean_(it.spec, 40), color: inv_clean_(it.color, 20),
      unit: inv_clean_(it.unit, 6) || '개', minStock: Math.max(0, Math.floor(inv_num_(it.minStock))) };
    if (!d.name) throw new Error('품목명을 입력해 주세요.');
    const now = inv_time_();
    if (it.id) {
      const cur = inv_items_().find(function (x) { return x.id === it.id; });
      if (!cur) throw new Error('품목을 찾지 못했습니다. 다른 곳에서 삭제했을 수 있습니다.');
      sh.getRange(cur.row, 2, 1, 6).setValues([[d.category, d.name, d.spec, d.color, d.unit, d.minStock]]);
      sh.getRange(cur.row, 10).setValue(now);
      inv_audit_('품목 수정', inv_label_(cur) + ' → ' + inv_label_(d) + ' · 최소재고 ' + d.minStock);
      return { ok: true };
    }
    const init = Math.max(0, Math.floor(inv_num_(it.initStock))), id = inv_id_('I');
    sh.appendRow([id, d.category, d.name, d.spec, d.color, d.unit, d.minStock, init, now, now]);
    if (init > 0) inv_sh_('입출고').appendRow([inv_id_('L'), Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd'), '입고', id, inv_label_(d), init, '처음 등록 (기초 재고)', now, inv_who_()]);
    inv_audit_('품목 추가', '[' + d.category + '] ' + inv_label_(d) + (init ? ' · 기초 재고 ' + init + d.unit : ''));
    return { ok: true, id: id };
  } finally { lock.releaseLock(); }
}

function app_inv_addLog(l) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const it = inv_items_().find(function (x) { return x.id === l.itemId; });
    if (!it) throw new Error('품목을 찾지 못했습니다. 화면을 새로고침해 주세요.');
    const qty = Math.floor(inv_num_(l.qty)); if (!(qty > 0)) throw new Error('수량을 1 이상으로 입력해 주세요.');
    const type = l.type === 'out' ? 'out' : 'in';
    if (type === 'out' && qty > it.stock) throw new Error('현재 재고가 ' + it.stock + it.unit + '라서 ' + qty + ' 출고할 수 없습니다.');
    let emp = null;
    if (type === 'out' && l.empId) { emp = inv_emps_().find(function (x) { return x.id === l.empId; }); if (!emp) throw new Error('직원을 찾지 못했습니다.'); }
    const next = type === 'in' ? it.stock + qty : it.stock - qty, day = /^\d{4}-\d{2}-\d{2}$/.test(String(l.date || '')) ? l.date : Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
    const now = inv_time_(), lid = inv_id_('L'), memo = inv_clean_(l.memo, 80);
    const price = type === 'in' ? Math.max(0, Math.round(inv_num_(l.price) * 100) / 100) : 0, amount = Math.round(qty * price);
    inv_sh_('입출고').appendRow([lid, day, type === 'in' ? '입고' : '출고', it.id, inv_label_(it), qty, emp ? inv_clean_('[직원 출고] ' + emp.name + (memo ? ' · ' + memo : ''), 80) : memo, now, inv_who_(), price ? price : '', price ? amount : '']);
    const sh = inv_sh_('품목'); sh.getRange(it.row, 8).setValue(next); sh.getRange(it.row, 10).setValue(now);
    if (emp) inv_sh_('직원재고').appendRow([inv_id_('E'), day, '입고', emp.id, emp.name, it.id, inv_label_(it), qty, memo || '본사 출고', lid, now, inv_who_()]);
    inv_audit_(type === 'in' ? '입고' : '출고', inv_label_(it) + ' ' + qty + it.unit + (emp ? ' → ' + emp.name : '') + (memo ? ' (' + memo + ')' : '') + ' · 현재 ' + next + it.unit);
    return { ok: true, stock: next, id: lid };
  } finally { lock.releaseLock(); }
}

function app_inv_cancelLog(id) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const lg = inv_logs_().find(function (x) { return x.id === id; }); if (!lg) return { ok: true };
    const it = inv_items_().find(function (x) { return x.id === lg.itemId; });
    const el = inv_elogs_().find(function (x) { return x.link === id; });
    if (el) {
      const bal = (inv_empBal_(inv_elogs_().filter(function (x) { return x.empId === el.empId && x.itemId === el.itemId; }))[0] || { bal: 0 }).bal;
      if (el.type === 'in' && bal < el.qty) throw new Error(el.empName + '님이 이미 일부를 사용·반납해서 이 출고를 취소할 수 없습니다. (남은 ' + bal + ')');
      if (el.type === 'return' && it && it.stock < lg.qty) throw new Error('본사 재고가 ' + it.stock + '라서 이 반납을 취소할 수 없습니다.');
    }
    if (it) { const back = lg.type === 'in' ? it.stock - lg.qty : it.stock + lg.qty, sh = inv_sh_('품목'); sh.getRange(it.row, 8).setValue(Math.max(0, back)); sh.getRange(it.row, 10).setValue(inv_time_()); }
    // 행 번호가 바뀌지 않게 아래쪽부터 지움
    if (el) inv_sh_('직원재고').deleteRow(el.row);
    inv_sh_('입출고').deleteRow(lg.row);
    inv_audit_('기록 취소', lg.date + ' ' + (lg.type === 'in' ? '입고' : '출고') + ' ' + lg.itemName + ' ' + lg.qty + (lg.memo ? ' (' + lg.memo + ')' : ''));
    return { ok: true };
  } finally { lock.releaseLock(); }
}

/* =====================================================================
   파일 보관 — 사업자등록증·세금계산서 사본·대표 자료 사진을 내 구글 드라이브에 저장
   (폴더: 내 드라이브 / 월드네트웍스 업무관리 자료 / <종류>, 공유하지 않음)
   ===================================================================== */
API_FNS.push('app_file_upload');
function file_folder_(name, parent) { const it = parent.getFoldersByName(name); return it.hasNext() ? it.next() : parent.createFolder(name); }
function app_file_upload(dataUrl, folder, name) {
  const m = String(dataUrl || '').match(/^data:([^;,]+)(?:;[^,]*)?;base64,(.*)$/);
  if (!m) throw new Error('파일을 읽지 못했어요.');
  const bytes = Utilities.base64Decode(m[2]);
  if (bytes.length > 15 * 1024 * 1024) throw new Error('파일이 너무 커요 (15MB까지).');
  const safe = String(name || '파일').replace(/[\\/:*?"<>|]/g, '_').slice(0, 120);
  const root = file_folder_('월드네트웍스 업무관리 자료', DriveApp.getRootFolder());
  const sub = file_folder_(String(folder || '기타').replace(/[\\/]/g, '_'), root);
  const f = sub.createFile(Utilities.newBlob(bytes, m[1], safe));
  return { id: f.getId(), url: f.getUrl(), name: f.getName(), folder: sub.getUrl() };
}

/** 여러 단계 폴더에 저장 — path 예: ['현금영수증 일괄발급', '20261218'] (없으면 만듦) */
API_FNS.push('app_file_upload_to');
function app_file_upload_to(dataUrl, path, name) {
  const m = String(dataUrl || '').match(/^data:([^;,]+)(?:;[^,]*)?;base64,(.*)$/);
  if (!m) throw new Error('파일을 읽지 못했어요.');
  const bytes = Utilities.base64Decode(m[2]);
  if (bytes.length > 15 * 1024 * 1024) throw new Error('파일이 너무 커요 (15MB까지).');
  const safe = String(name || '파일').replace(/[\\/:*?"<>|]/g, '_').slice(0, 120);
  let dir = file_folder_('월드네트웍스 업무관리 자료', DriveApp.getRootFolder());
  (Array.isArray(path) ? path : [path]).slice(0, 5).forEach(function (p) {
    const nm = String(p || '').replace(/[\\/]/g, '_').trim().slice(0, 80);
    if (nm) dir = file_folder_(nm, dir);
  });
  const f = dir.createFile(Utilities.newBlob(bytes, m[1], safe));
  return { id: f.getId(), url: f.getUrl(), name: f.getName(), folder: dir.getUrl() };
}

/* =====================================================================
   드라이브에 이미 있는 사업자등록증 찾기 (스케줄러 첨부, 예전 거래처관리 폴더) — 읽기만 함
   업무관리의 사업자등록증 폴더에 있는 것은 이미 정리된 것이라 뺌
   ===================================================================== */
API_FNS.push('app_cert_files', 'app_cert_get');
function cert_ok_(f) { return /사업자등록증/.test(f.getName()) && /^(image\/|application\/pdf)/.test(f.getMimeType()); }
function app_cert_files() {
  const own = {}, root = DriveApp.getRootFolder().getFoldersByName('월드네트웍스 업무관리 자료');
  if (root.hasNext()) { const d = root.next().getFoldersByName('사업자등록증'); if (d.hasNext()) { const it = d.next().getFiles(); while (it.hasNext()) own[it.next().getId()] = 1; } }
  const out = [], it = DriveApp.searchFiles("title contains '사업자등록증' and trashed = false and 'me' in owners and mimeType != 'application/vnd.google-apps.folder'");
  while (it.hasNext() && out.length < 300) {
    const f = it.next(); if (own[f.getId()] || !cert_ok_(f)) continue;
    out.push({ id: f.getId(), name: f.getName(), size: f.getSize(), at: Utilities.formatDate(f.getDateCreated(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm') });
  }
  return out.sort(function (a, b) { return a.at < b.at ? 1 : -1; });
}
function app_cert_get(id) {
  const f = DriveApp.getFileById(String(id || ''));
  if (!cert_ok_(f)) throw new Error('사업자등록증 파일이 아니에요.');
  if (f.getSize() > 15 * 1024 * 1024) throw new Error('파일이 너무 커요 (15MB까지).');
  const b = f.getBlob();
  return { name: f.getName(), mime: f.getMimeType(), data: Utilities.base64Encode(b.getBytes()) };
}

/* =====================================================================
   자동 백업 — 매일 새벽 6시, 업무관리 DB 시트를 통째로 복사
   (내 드라이브 / 월드네트웍스 업무관리 자료 / BACK UP, 지우지 않고 모두 보관)
   ===================================================================== */
API_FNS.push('app_backup_info', 'app_backup_now');
function bak_folder_() {
  const root = file_folder_('월드네트웍스 업무관리 자료', DriveApp.getRootFolder());
  const it = root.getFoldersByName('BACK UP'); if (it.hasNext()) return it.next();
  const old = root.getFoldersByName('백업');           // 처음 만든 '백업' 폴더는 이름만 BACK UP 으로 바꿈 (안의 백업 그대로)
  if (old.hasNext()) { const f = old.next(); f.setName('BACK UP'); return f; }
  return root.createFolder('BACK UP');
}
function bak_ensure_() {
  const has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'bak_run'; });
  if (!has) ScriptApp.newTrigger('bak_run').timeBased().everyDays(1).atHour(6).nearMinute(0).inTimezone('Asia/Seoul').create();
}
function bak_run() {
  const ss = erp_ss_(), folder = bak_folder_();
  const name = '업무관리 DB 백업 ' + Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm');
  const copy = DriveApp.getFileById(ss.getId()).makeCopy(name, folder);
  let n = 0; const it = folder.getFiles(); while (it.hasNext()) { if (it.next().getName().indexOf('업무관리 DB 백업 ') === 0) n++; }
  PropertiesService.getScriptProperties().setProperty('BAK_LAST', name);
  return { name: name, url: copy.getUrl(), kept: n };
}
function app_backup_info() {
  bak_ensure_();
  const f = bak_folder_();
  return { last: PropertiesService.getScriptProperties().getProperty('BAK_LAST') || '', folder: f.getUrl(),
    trigger: ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'bak_run'; }) };
}
function app_backup_now() { bak_ensure_(); return bak_run(); }

/** 편집기에서 실행: 스케줄러에서 보낸 거래처를 지금 합치기 */
function 거래처공유_지금합치기() { Logger.log('합친 거래처: ' + erp_absorb_(erp_ss_()) + '곳'); }

/* =====================================================================
   급여관리 대장 (work/payroll.html) — 문서 하나(설정·직원·월별 급여대장 등)를 한 줄로 저장
   탭: 업무관리 DB › '급여_문서' (A 경로 · B 고친 시각 · C~ JSON 조각). 새벽 6시 DB 백업에 함께 들어감
   ===================================================================== */
API_FNS.push('app_pay_load', 'app_pay_batch', 'app_pay_file', 'app_pay_mail', 'app_pay_lastBackup');
const PAY_TAB = '급여_문서', PAY_CHUNK = 45000;
function pay_sh_() {
  const ss = erp_ss_(); let sh = ss.getSheetByName(PAY_TAB);
  if (!sh) { sh = ss.insertSheet(PAY_TAB); sh.getRange(1, 1, 1, 3).setValues([['경로', '고친 시각', '내용(JSON)']]).setFontWeight('bold').setBackground('#e8eef7'); sh.setFrozenRows(1); }
  return sh;
}
function app_pay_load() {
  const sh = pay_sh_(), last = sh.getLastRow(), docs = {};
  if (last < 2) return { docs: docs };
  const vals = sh.getRange(2, 1, last - 1, Math.max(3, sh.getLastColumn())).getValues();
  vals.forEach(function (r) {
    const p = String(r[0] || ''); if (!p) return;
    const txt = r.slice(2).map(function (c) { return String(c === null ? '' : c); }).join('');
    try { docs[p] = JSON.parse(txt); } catch (e) {}
  });
  return { docs: docs };
}
/** ops: [{op:'put'|'del', path, body}] */
function app_pay_batch(ops) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = pay_sh_();
    const last = sh.getLastRow();
    const paths = last >= 2 ? sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
    const now = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
    const dels = [];
    (ops || []).forEach(function (o) {
      const p = String(o.path || ''); if (!/^[a-z]+\/[\w\-.]+$/i.test(p)) return;
      let i = paths.indexOf(p);
      if (o.op === 'del') { if (i >= 0) dels.push(i + 2); return; }
      const txt = JSON.stringify(o.body === undefined ? null : o.body), parts = [];
      for (let k = 0; k < txt.length; k += PAY_CHUNK) parts.push(txt.slice(k, k + PAY_CHUNK));
      if (!parts.length) parts.push('null');
      if (i < 0) { paths.push(p); i = paths.length - 1; }
      const row = i + 2, width = Math.max(sh.getLastColumn(), 2 + parts.length);
      if (sh.getMaxColumns() < width) sh.insertColumnsAfter(sh.getMaxColumns(), width - sh.getMaxColumns());
      const line = [p, now].concat(parts); while (line.length < width) line.push('');
      const rg = sh.getRange(row, 1, 1, width); rg.setNumberFormat('@'); rg.setValues([line]);
    });
    dels.sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
    return { saved: (ops || []).length };
  } finally { lock.releaseLock(); }
}
/** 파일 보관: folderId(기존 '급여관리 백업' 폴더 등)가 있으면 거기에, 없으면 업무관리 자료 / path */
function app_pay_file(dataUrl, name, folderId, path) {
  if (folderId) {
    try {
      const dir = DriveApp.getFolderById(folderId);
      const m = String(dataUrl || '').match(/^data:([^;,]+)(?:;[^,]*)?;base64,(.*)$/);
      if (!m) throw new Error('파일을 읽지 못했어요.');
      const f = dir.createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], String(name || '파일').replace(/[\\/:*?"<>|]/g, '_').slice(0, 120)));
      return { id: f.getId(), url: f.getUrl(), name: f.getName(), folder: dir.getUrl(), viewUrl: f.getUrl() };
    } catch (e) { if (/읽지 못했어요/.test(e.message)) throw e; }
  }
  const r = app_file_upload_to(dataUrl, path && path.length ? path : ['급여관리 백업'], name);
  r.viewUrl = r.url; return r;
}
/** 급여명세서 메일: a = {to:[...], subject, body, attachments:[{content(base64), filename, mimeType}]} */
function app_pay_mail(a, draft) {
  a = a || {};
  const to = (Array.isArray(a.to) ? a.to : [a.to]).filter(function (x) { return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(x || '').trim()); }).join(',');
  if (!to) throw new Error('받는 사람 이메일이 없어요.');
  const att = (a.attachments || []).map(function (x) { return Utilities.newBlob(Utilities.base64Decode(x.content), x.mimeType || 'application/pdf', x.filename || '첨부.pdf'); });
  if (draft) { const d = GmailApp.createDraft(to, String(a.subject || ''), String(a.body || ''), { attachments: att }); return { draft: d.getId() }; }
  MailApp.sendEmail({ to: to, subject: String(a.subject || ''), body: String(a.body || ''), attachments: att });
  return { sent: to };
}
/** 드라이브에서 가장 최근 '급여관리_백업_*.json' (claude.ai 급여관리 대장에서 만든 백업) */
function app_pay_lastBackup() {
  const it = DriveApp.searchFiles("title contains '급여관리_백업_' and trashed = false"); let best = null;
  while (it.hasNext()) { const f = it.next(); if (!/\.json$/i.test(f.getName())) continue; if (!best || f.getLastUpdated() > best.getLastUpdated()) best = f; }
  if (!best) return null;
  return { name: best.getName(), at: best.getLastUpdated().getTime(), text: best.getBlob().getDataAsString('UTF-8') };
}

/* =====================================================================
   창호 견적·도면 검토 (estimate/) — 견적 하나, 단가표, 템플릿, 설정을 각각 한 줄로 저장
   탭: 업무관리 DB › '견적_문서' (A 경로 · B 제목 · C 고친 시각 · D 판 번호 · E~ JSON 조각). 새벽 6시 DB 백업에 함께 들어감
   JSON 조각은 앞에 '|'를 붙여 저장 (조각이 = 나 ' 로 시작하면 시트가 글자를 바꾸기 때문)
   ===================================================================== */
API_FNS.push('app_est_load', 'app_est_batch');
const EST_TAB = '견적_문서', EST_CHUNK = 45000, EST_COL = 5;
function est_sh_() {
  const ss = erp_ss_(); let sh = ss.getSheetByName(EST_TAB);
  if (!sh) { sh = ss.insertSheet(EST_TAB); sh.getRange(1, 1, 1, EST_COL).setValues([['경로', '제목', '고친 시각', '판 번호', '내용(JSON)']]).setFontWeight('bold').setBackground('#e8eef7'); sh.setFrozenRows(1); }
  return sh;
}
/** known: {경로: 판 번호} — 이미 가진 판과 같은 문서는 내용을 빼고 보냄. 거래처·현장 목록도 함께 */
function app_est_load(known) {
  known = known || {};
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  const docs = {}, list = {};
  try {
    const sh = est_sh_(), last = sh.getLastRow();
    if (last >= 2) sh.getRange(2, 1, last - 1, Math.max(EST_COL, sh.getLastColumn())).getValues().forEach(function (r) {
      const p = String(r[0] || ''), rev = String(r[3] || ''); if (!p) return;
      list[p] = rev;
      if (known[p] === rev) return;
      docs[p] = { rev: rev, body: JSON.parse(r.slice(EST_COL - 1).map(function (c) { return String(c === null ? '' : c).slice(1); }).join('')) };
    });
  } finally { lock.releaseLock(); }
  const ss = erp_ss_(), pick = function (k, f) {
    const sh = ss.getSheetByName(ERP_TABS[k]);
    return (sh ? erp_readTab_(sh) : []).filter(function (o) { return o.id && o.name; }).map(function (o) { const x = {}; f.forEach(function (n) { if (o[n] !== undefined) x[n] = String(o[n]); }); return x; });
  };
  return { docs: docs, list: list, clients: pick('clients', ['id', 'name', 'kind', 'ceo', 'tel', 'addr']), sites: pick('sites', ['id', 'name', 'client', 'status', 'addr']) };
}
/** ops: [{op:'put'|'del', path, title, rev(내가 받았던 판), next(새 판), body}] — 그 사이 다른 PC가 고쳤으면 저장하지 않고 conflict로 알려 줌 */
function app_est_batch(ops) {
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = est_sh_(), saved = [], conflict = [], dels = [];
    const last = sh.getLastRow(), rows = last >= 2 ? sh.getRange(2, 1, last - 1, 4).getValues().map(function (r) { return { p: String(r[0]), rev: String(r[3]) }; }) : [];
    const now = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss');
    (ops || []).forEach(function (o) {
      const p = String(o.path || ''); if (!/^[a-z]+\/[\w\-.]+$/i.test(p)) throw new Error('저장할 수 없는 문서예요: ' + p);
      let i = -1; rows.forEach(function (x, k) { if (x.p === p) i = k; });
      const cur = i < 0 ? '' : rows[i].rev;
      if (o.op === 'del' && i < 0) { saved.push(p); return; }
      if (cur !== String(o.rev || '')) { conflict.push(p); return; }
      if (o.op === 'del') { dels.push(i + 2); saved.push(p); return; }
      if (o.body === undefined || o.body === null) throw new Error('내용이 비어 있어요: ' + p);
      const txt = JSON.stringify(o.body), line = [p, String(o.title || '').slice(0, 200), now, String(o.next)];
      for (let k = 0; k < txt.length; k += EST_CHUNK) line.push('|' + txt.slice(k, k + EST_CHUNK));
      if (i < 0) { rows.push({ p: p, rev: '' }); i = rows.length - 1; }
      const row = i + 2, width = Math.max(sh.getLastColumn(), line.length);
      if (sh.getMaxColumns() < width) sh.insertColumnsAfter(sh.getMaxColumns(), width - sh.getMaxColumns());
      if (sh.getMaxRows() < row) sh.insertRowsAfter(sh.getMaxRows(), row - sh.getMaxRows());
      while (line.length < width) line.push('');
      const rg = sh.getRange(row, 1, 1, width); rg.setNumberFormat('@'); rg.setValues([line]);
      rows[i].rev = String(o.next); saved.push(p);
    });
    dels.sort(function (a, b) { return b - a; }).forEach(function (r) { sh.deleteRow(r); });
    return { saved: saved, conflict: conflict };
  } finally { lock.releaseLock(); }
}
