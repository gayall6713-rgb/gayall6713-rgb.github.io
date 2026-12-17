/**
 * 우리집 자금관리 서버 (구글 Apps Script)
 * - 프로그램: https://gayall6713-rgb.github.io/money/
 * - 배포: 웹 앱 / 실행: 나 / 액세스: 모든 사용자  — 비밀번호가 맞아야만 자료에 접근
 * - 자료: 내 구글 드라이브 '우리집 자금관리' 폴더의 우리집자금관리_data.json
 * - 백업: 같은 폴더의 '백업' 폴더에 하루 한 번 사본 (최근 60개 보관)
 * - 자료 넣는 곳: 신랑 / 나 / 모임통장 폴더 안의 통장·카드별 폴더에 엑셀을 넣으면 프로그램을 열 때 자동 입력 → '처리 완료' / '확인 필요' 폴더로 옮김
 */
const FOLDER_NAME = '우리집 자금관리';
const FILE_NAME = '우리집자금관리_data.json';
const KEEP_BACKUPS = 60;
const INBOX_NAME = '자료 넣는 곳', DONE_NAME = '처리 완료', CHECK_NAME = '확인 필요';
const INBOX_MAX_FILES = 20, INBOX_MAX_BYTES = 15 * 1024 * 1024;

function doGet() {
  return HtmlService.createHtmlOutput('<p style="font-family:sans-serif">우리집 자금관리 서버입니다. 프로그램은 <a href="https://gayall6713-rgb.github.io/money/" target="_top">여기</a>에서 여세요.</p>');
}

function doPost(e) {
  let req = {};
  try { req = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (x) { return out_({ ok: false, error: '잘못된 요청입니다.' }); }
  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty('API_PASS');
  const pw = String(req.password || '');

  if (req.action === 'status') return out_({ ok: true, ready: !!saved });
  if (!saved) {
    if (req.action === 'login') {
      if (pw.length < 6) return out_({ ok: false, error: 'SHORT' });
      props.setProperty('API_PASS', hash_(pw));
      return out_({ ok: true, created: true });
    }
    return out_({ ok: false, error: 'NOPASS' });
  }
  if (hash_(pw) !== saved) { Utilities.sleep(800); return out_({ ok: false, error: 'AUTH' }); }

  switch (req.action) {
    case 'login': return out_({ ok: true });
    case 'setPass': {
      const np = String(req.newPassword || '');
      if (np.length < 6) return out_({ ok: false, error: '비밀번호는 6자 이상으로 정해 주세요.' });
      props.setProperty('API_PASS', hash_(np));
      return out_({ ok: true });
    }
    case 'rev':
      return out_({ ok: true, rev: props.getProperty('REV') || '', user: props.getProperty('REV_USER') || '' });
    case 'load': {
      const f = file_(false);
      let data = null;
      if (f) { const t = f.getBlob().getDataAsString('UTF-8'); if (t && t !== '{}') data = JSON.parse(t); }
      return out_({ ok: true, data: data, rev: props.getProperty('REV') || '', user: props.getProperty('REV_USER') || '' });
    }
    case 'save': {
      const lock = LockService.getScriptLock();
      if (!lock.tryLock(20000)) return out_({ ok: false, error: '다른 저장이 진행 중입니다. 잠시 후 다시 시도하세요.' });
      try {
        const cur = props.getProperty('REV') || '';
        if (!req.force && cur && req.baseRev !== cur) {
          return out_({ ok: false, error: 'CONFLICT', rev: cur, user: props.getProperty('REV_USER') || '' });
        }
        if (!req.data || !req.data.accounts) return out_({ ok: false, error: '자료 형식이 올바르지 않습니다.' });
        const body = JSON.stringify(req.data);
        const f = file_(true);
        f.setContent(body);
        dailyBackup_(f, props);
        const user = String(req.user || '').slice(0, 20);
        const rev = new Date().toISOString() + '|' + user;
        props.setProperty('REV', rev);
        props.setProperty('REV_USER', user);
        return out_({ ok: true, rev: rev });
      } finally { lock.releaseLock(); }
    }
    case 'inbox': return out_(inbox_(req.accounts || []));
    case 'inboxDone': {
      const ib = sub_(folder_(), INBOX_NAME), done = sub_(ib, DONE_NAME), chk = sub_(ib, CHECK_NAME);
      (req.done || []).forEach(function (d) {
        try { const f = DriveApp.getFileById(d.id); f.moveTo(d.ok ? done : chk); f.setDescription((d.ok ? '완료: ' : '확인 필요: ') + String(d.msg || '').slice(0, 400)); } catch (e) {}
      });
      return out_({ ok: true });
    }
  }
  return out_({ ok: false, error: '허용되지 않은 기능입니다.' });
}

function sub_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}
/** '자료 넣는 곳' 폴더: 통장·카드별 폴더를 맞추고, 새 파일을 프로그램에 넘김 (읽기는 프로그램이 함) */
function inbox_(accounts) {
  const ib = sub_(folder_(), INBOX_NAME), done = sub_(ib, DONE_NAME), chk = sub_(ib, CHECK_NAME);
  const skip = {}; skip[done.getId()] = 1; skip[chk.getId()] = 1;
  // 통장·카드 폴더 찾기 (명의별 폴더 안에 있어도 찾음)
  const byAcc = {};
  (function find(folder) {
    const it = folder.getFolders();
    while (it.hasNext()) { const f = it.next(); if (skip[f.getId()]) continue; const d = f.getDescription() || '';
      if (d.indexOf('acc:') === 0) byAcc[d.slice(4)] = f; else find(f); }
  })(ib);
  // 명의별 폴더(신랑 / 나 / 공동 / 모임통장) 안에 통장·카드 폴더를 둠. 있던 폴더는 파일째 옮김
  accounts.forEach(function (a) {
    const name = String(a.label || '').replace(/[\/\\:*?"<>|]/g, ' ').trim().slice(0, 80);
    if (!a.id || !name) return;
    const pname = String(a.parent || '').replace(/[\/\\:*?"<>|]/g, ' ').trim().slice(0, 40);
    const parent = pname ? sub_(ib, pname) : ib;
    let f = byAcc[a.id];
    if (!f) { f = parent.createFolder(name); f.setDescription('acc:' + a.id); byAcc[a.id] = f; }
    else {
      if (f.getName() !== name) f.setName(name);
      const ps = f.getParents(); if (!ps.hasNext() || ps.next().getId() !== parent.getId()) f.moveTo(parent);
    }
  });
  const files = []; let bytes = 0;
  (function walk(folder, path, accId) {
    const fs = folder.getFiles();
    while (fs.hasNext() && files.length < INBOX_MAX_FILES) {
      const f = fs.next(), mime = f.getMimeType(), o = { id: f.getId(), name: f.getName(), path: path, accId: accId || '' };
      if (mime === MimeType.GOOGLE_SHEETS) o.err = '구글 시트 파일은 읽지 못합니다 — 엑셀(.xlsx)로 내려받아 넣어 주세요';
      else if (!/\.(xlsx|xls|xlsm|csv|txt|pdf)$/i.test(o.name) && !/excel|spreadsheet|csv|text\/plain|pdf/.test(mime)) o.err = '엑셀·CSV·PDF 파일이 아닙니다';
      else { const sz = f.getSize(); if (bytes + sz > INBOX_MAX_BYTES && files.length) break; bytes += sz; o.b64 = Utilities.base64Encode(f.getBlob().getBytes()); }
      files.push(o);
    }
    const subs = folder.getFolders();
    while (subs.hasNext() && files.length < INBOX_MAX_FILES) {
      const sf = subs.next(); if (skip[sf.getId()]) continue;
      const d = sf.getDescription() || '';
      walk(sf, path ? path + '/' + sf.getName() : sf.getName(), accId || (d.indexOf('acc:') === 0 ? d.slice(4) : ''));
    }
  })(ib, '', '');
  return { ok: true, folder: ib.getUrl(), files: files };
}
function folder_() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}
function file_(create) {
  const fo = folder_(), it = fo.getFilesByName(FILE_NAME);
  if (it.hasNext()) return it.next();
  return create ? fo.createFile(FILE_NAME, '{}', 'application/json') : null;
}
function dailyBackup_(f, props) {
  const today = Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd');
  if (props.getProperty('LAST_BAK') === today) return;
  const fo = folder_(), bi = fo.getFoldersByName('백업');
  const bak = bi.hasNext() ? bi.next() : fo.createFolder('백업');
  f.makeCopy('우리집자금관리_' + today + '.json', bak);
  props.setProperty('LAST_BAK', today);
  const files = [], it = bak.getFiles();
  while (it.hasNext()) files.push(it.next());
  files.sort((a, b) => b.getDateCreated() - a.getDateCreated());
  files.slice(KEEP_BACKUPS).forEach(x => x.setTrashed(true));
}
function hash_(s) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, 'woorijip-money:' + s, Utilities.Charset.UTF_8));
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** 처음 한 번 편집기에서 실행해 드라이브 권한을 허용하세요. (폴더가 만들어집니다) */
function setup() { folder_(); Logger.log('준비 완료: 드라이브에 "' + FOLDER_NAME + '" 폴더가 있습니다.'); }
