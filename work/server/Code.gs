/**
 * 월드네트웍스 업무관리 서버 (업무관리 프로그램 전용)
 * - 프로그램 화면: https://gayall6713-rgb.github.io/work/
 * - 자료는 구글 드라이브의 '월드네트웍스 업무관리 DB' 시트에 탭별로 저장됩니다. (처음 저장할 때 자동 생성)
 * - 입력은 프로그램 화면에서만 합니다. 시트는 자료 창고(DB) 역할입니다.
 * - 배포: 웹 앱 / 실행: 나 / 액세스: 모든 사용자. 비밀번호가 맞아야만 자료에 접근합니다.
 * - 비밀번호: 처음 로그인할 때 넣은 비밀번호가 업무관리 비밀번호로 정해집니다. 이후에는 프로그램에서 바꿀 수 있습니다.
 */
let API_USER_ = '';
const API_FNS = ['app_erp_load', 'app_erp_save', 'app_erp_info'];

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
  cardRules: '업무_카드분류규칙', deductions: '업무_공제여부', freight: '업무_운송료', cardSales: '업무_카드매출'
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

/** 프로그램을 열 때: 모든 자료 읽기 */
function app_erp_load() {
  const ss = erp_ss_(), db = {};
  Object.keys(ERP_TABS).forEach(function (k) {
    const sh = ss.getSheetByName(ERP_TABS[k]);
    const rows = sh ? erp_readTab_(sh) : [];
    db[k] = k === 'company' ? (rows[0] || {}) : rows;
  });
  const empty = Object.keys(ERP_TABS).every(function (k) { return k === 'company' ? !Object.keys(db.company).length : !db[k].length; });
  return { db: db, empty: empty, url: ss.getUrl(), at: new Date().getTime() };
}

/** 바뀐 묶음만 저장: parts = { clients: [...], company: {...}, ... } */
function app_erp_save(parts) {
  parts = parts || {};
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const ss = erp_ss_(), names = [];
    Object.keys(parts).forEach(function (k) {
      if (!ERP_TABS[k]) return;
      const rows = k === 'company' ? [parts[k] || {}] : (Array.isArray(parts[k]) ? parts[k] : []);
      erp_writeTab_(ss, ERP_TABS[k], rows);
      names.push(ERP_TABS[k].replace('업무_', '') + ' ' + (k === 'company' ? 1 : rows.length) + '건');
    });
    if (names.length) {
      let lg = ss.getSheetByName(ERP_LOG);
      if (!lg) { lg = ss.insertSheet(ERP_LOG); lg.appendRow(['시각', '누가', '저장한 자료']); lg.setFrozenRows(1); }
      lg.appendRow([Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm:ss'), API_USER_ || '편집기', names.join(', ')]);
    }
    return { at: new Date().getTime(), saved: names.length };
  } finally { lock.releaseLock(); }
}

function app_erp_info() { const ss = erp_ss_(); return { url: ss.getUrl(), name: ss.getName() }; }
