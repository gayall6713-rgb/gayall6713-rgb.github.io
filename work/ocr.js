/* 글자 인식 — 거래처관리 프로그램(worldnetworks_clients)의 사업자등록증·세금계산서 인식 코드를 그대로 가져옴 */
(function(){
'use strict';
const digits = v => String(v || '').replace(/\D/g, '');
const fmtBizNo = v => { const d = digits(v); return d.length === 10 ? d.slice(0, 3) + '-' + d.slice(3, 5) + '-' + d.slice(5) : String(v || '').trim(); };
/* ---------- 이미지 준비 ---------- */
const isHeic = f => /\.(heic|heif)$/i.test((f && f.name) || '') || /image\/hei[cf]/i.test((f && f.type) || '');
const isPdf = f => /pdf/i.test((f && f.type) || '') || /\.pdf$/i.test((f && f.name) || '');
function loadScript(src) { return new Promise((res, rej) => { const s = document.createElement('script'); s.src = src; s.onload = res; s.onerror = rej; document.head.appendChild(s); }); }
async function normalizeImage(file) {
  if (!isHeic(file)) return file;
  if (typeof heic2any === 'undefined') await loadScript('https://cdn.jsdelivr.net/npm/heic2any@0.0.4/dist/heic2any.min.js');
  let out = await heic2any({ blob: file, toType: 'image/jpeg', quality: 0.9 });
  if (Array.isArray(out)) out = out[0];
  return new File([out], (file.name || 'photo').replace(/\.(heic|heif)$/i, '') + '.jpg', { type: 'image/jpeg' });
}
function loadImg(src) { return new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = src; }); }
/* 보관용: 긴 변 1600px JPEG */
function canvasToStore(c) {
  const s = Math.min(1, 1600 / Math.max(c.width, c.height));
  const o = document.createElement('canvas'); o.width = Math.round(c.width * s); o.height = Math.round(c.height * s);
  const x = o.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, o.width, o.height); x.drawImage(c, 0, 0, o.width, o.height);
  return o.toDataURL('image/jpeg', 0.82);
}
/* 글자 인식용: 흑백·대비 강화, 작은 사진은 키움 */
function ocrCanvas(img) {
  const scale = Math.min(3, Math.max(1, 2000 / img.width));
  const c = document.createElement('canvas'); c.width = Math.round(img.width * scale); c.height = Math.round(img.height * scale);
  const x = c.getContext('2d'); x.fillStyle = '#fff'; x.fillRect(0, 0, c.width, c.height);
  x.filter = 'grayscale(1) contrast(1.35)'; x.drawImage(img, 0, 0, c.width, c.height);
  return c;
}
async function pdfFirstPage(file) {
  const lib = await import('https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.min.mjs');
  lib.GlobalWorkerOptions.workerSrc = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.worker.min.mjs';
  const pdf = await lib.getDocument({ data: await file.arrayBuffer() }).promise;
  const page = await pdf.getPage(1), vp = page.getViewport({ scale: 2.5 });
  const c = document.createElement('canvas'); c.width = vp.width; c.height = vp.height;
  const ctx = c.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
  await page.render({ canvasContext: ctx, viewport: vp }).promise;
  let txt = '';
  try {
    const tc = await page.getTextContent(); let lastY = null;
    tc.items.forEach(it => { const y = Math.round(it.transform[5]); txt += (lastY !== null && Math.abs(y - lastY) > 3 ? '\n' : ' ') + it.str; lastY = y; });
  } catch (e) {}
  return { canvas: c, text: txt.trim() };
}

/* ---------- 사업자등록증 글자 → 항목 ---------- */
const bzLab = w => w.split('').map(ch => ch.replace(/[()]/g, '\\$&')).join('\\s*');
const LABELS = ['등록번호', '상호', '법인명', '대표자', '성명', '생년월일', '개업연월일', '법인등록번호', '사업장소재지', '본점소재지', '사업의종류', '업태', '종목', '발급사유', '공동사업자', '사업자단위', '전자세금계산서', '전자우편', '세무서장'];
const LABEL_RE = new RegExp('^(' + LABELS.map(bzLab).join('|') + ')');
/* 사업의 종류 (업태·종목) — 한 줄형, 머리글+아래 줄형, 업태/종목 줄 분리형, 글자 깨짐까지 처리 */
const T_RE = /업\s*[태대테태]|엽\s*태/, I_RE = /[종중총좀]\s*[목묵못옥]/;
const KIND_END = /발\s*급\s*사\s*유|공\s*동\s*사\s*업|사업자\s*단위|단\s*위\s*과\s*세|전\s*자\s*세\s*금|전\s*자\s*우\s*편|세\s*무\s*서\s*장|\d{4}\s*년\s*\d|발\s*급\s*일/;
function parseKinds(lines) {
  const s0 = lines.findIndex(l => /사\s*업\s*의\s*종\s*류|종\s*류\s*:/.test(l) || (T_RE.test(l) && !/소재지|상호|대표/.test(l)) || (I_RE.test(l) && !/소재지|상호|대표/.test(l)));
  if (s0 < 0) return {};
  const sec = [];
  for (let j = s0; j < Math.min(lines.length, s0 + 9); j++) {
    let l = lines[j];
    if (j > s0 && KIND_END.test(l)) break;
    if (j > s0 && /:/.test(l) && !T_RE.test(l) && !I_RE.test(l)) break;
    l = l.replace(/^.*?(사\s*업\s*의\s*종\s*류|종\s*류)\s*[:.]?/, '').replace(/[|_[\]{}]/g, ' ').trim();
    if (l) sec.push(l);
  }
  const types = [], items = [];
  const clean = v => String(v || '').replace(/^[\s:.\-·,]+|[\s:.\-,]+$/g, '').replace(/\s{2,}/g, ' ').trim();
  const lastWord = v => { const m = clean(v).match(/([가-힣][가-힣·,()]*)$/); return m && !/종류|업태|사업/.test(m[1]) ? m[1] : ''; };
  let headerOnly = false;
  sec.forEach(l => {
    const tm = l.match(T_RE), im = l.match(I_RE);
    if (tm && im && tm.index < im.index) {            // 업태 건설업 종목 창호공사업
      const t = clean(l.slice(tm.index + tm[0].length, im.index)), it = clean(l.slice(im.index + im[0].length));
      if (!t && !it) { headerOnly = true; return; }    // 업태 종목 (머리글만)
      if (t) types.push(t); if (it) items.push(it);
    } else if (im && !tm) {                          // (업태 못 읽음) ... 건설업 종목 창호공사업  /  종목 창호공사업
      const before = l.slice(0, im.index), it = clean(l.slice(im.index + im[0].length));
      const t = lastWord(before); if (t && types.length <= items.length) types.push(t);
      if (it) items.push(it); else headerOnly = true;
    } else if (tm && !im) {                          // 업태 건설업  (종목은 다음 줄)
      const t = clean(l.slice(tm.index + tm[0].length)); if (t) types.push(t); else headerOnly = true;
    } else if (/[가-힣]/.test(l) && l.length <= 50) {  // 이어지는 줄: 도매 및 소매업  창호
      const p = l.split(/\s{2,}/).length === 2 ? l.split(/\s{2,}/) : l.split(/\s+/);
      if (types.length > items.length && p.length === 1) { items.push(clean(p[0])); return; }
      if (p.length === 1) { if (headerOnly || types.length) types.push(clean(p[0])); return; }
      const it = p.pop(); types.push(clean(p.join(' '))); items.push(clean(it));
    }
  });
  return { type: types.filter(Boolean).join(', '), item: items.filter(Boolean).join(', ') };
}
function parseBizCert(text) {
  const raw = String(text || '').replace(/[：;]/g, ':').replace(/\r/g, '');
  const lines = raw.split('\n').map(l => l.trim()).filter(Boolean);
  const flat = raw.replace(/\s+/g, '');
  const out = {};
  const after = (re, line) => { const m = line.match(re); return m ? line.slice(m.index + m[0].length).replace(/^[\s:.\-|)]+/, '').trim() : ''; };
  // 등록번호
  const no = raw.match(/(\d{3})\s*[-–—~.]\s*(\d{2})\s*[-–—~.]\s*(\d{5})/) || flat.match(/등록번호[:]?(\d{10})/);
  if (no) out.bizNo = no[3] ? `${no[1]}-${no[2]}-${no[3]}` : fmtBizNo(no[1]);
  // 법인등록번호
  const cn = raw.match(new RegExp(bzLab('법인등록번호') + '\\s*:?\\s*(\\d{6})\\s*[-–—~]\\s*(\\d{7})')) || raw.match(/(\d{6})\s*[-–—]\s*(\d{7})/);
  if (cn) out.corpNo = cn[1] + '-' + cn[2];
  // 과세 유형 (제목 아래 괄호)
  if (/간이과세자/.test(flat)) out.taxType = '간이과세자';
  else if (/면세사업자/.test(flat)) out.taxType = '면세사업자';
  else if (/법인사업자|법인명\(단체명\)|법인등록번호/.test(flat)) out.taxType = '법인사업자';
  else if (/일반과세자/.test(flat)) out.taxType = '일반과세자';
  else if (/고유번호증|비영리/.test(flat)) out.taxType = '비영리·기타';
  // 개업연월일
  const od = raw.match(new RegExp(bzLab('개업연월일') + '\\s*:?\\s*(\\d{4})\\s*[년.\\-/]\\s*(\\d{1,2})\\s*[월.\\-/]\\s*(\\d{1,2})'));
  if (od) out.openDate = `${od[1]}-${od[2].padStart(2, '0')}-${od[3].padStart(2, '0')}`;

  lines.forEach((l, i) => {
    let v;
    if (!out.name && (v = after(new RegExp(bzLab('법인명') + '(\\s*\\(\\s*' + bzLab('단체명') + '\\s*\\))?|^' + bzLab('상호') + '(\\s*\\(\\s*' + bzLab('법인명') + '\\s*\\))?'), l)))
      out.name = v.split(/\s{2,}|\s+(?=대\s*표|성\s*명)/)[0].trim();
    if (!out.ceo && (v = after(new RegExp(bzLab('대표자') + '|^' + bzLab('성명')), l))) {
      v = v.split(new RegExp(bzLab('생년월일') + '|' + bzLab('개업') + '|' + bzLab('법인등록번호') + '|' + bzLab('주민') + '|\\d'))[0].replace(/[:|]/g, '').trim();
      if (/^[가-힣](\s?[가-힣]){1,4}$/.test(v)) v = v.replace(/\s/g, '');
      v = v.replace(/^\([^)]*\)\s*/, ""); if (v) out.ceo = v;
    }
    const addrOf = re => {
      let a = after(re, l); if (!a) return '';
      const nx = lines[i + 1];
      const ended = /(\d+(-\d+)?\s*(번지|층|호)?|\))$/.test(a) && !/^\(/.test(nx || '');
      if (nx && !ended && !LABEL_RE.test(nx) && !/:/.test(nx) && !/업\s*태|종\s*목|사\s*업\s*의|발\s*급|전\s*자/.test(nx) && nx.length < 40 && /[가-힣0-9]/.test(nx) && !/[a-z]{2}/i.test(nx)) a += ' ' + nx;
      return a.replace(/\s{2,}/g, ' ');
    };
    if (!out.addr && (v = addrOf(new RegExp(bzLab('사업장') + '\\s*' + bzLab('소재지'))))) out.addr = v;
    if (!out.hqAddr && (v = addrOf(new RegExp(bzLab('본점') + '\\s*' + bzLab('소재지'))))) out.hqAddr = v;
  });
  const kd = parseKinds(lines);
  if (kd.type) out.bizType = kd.type;
  if (kd.item) out.bizItem = kd.item;
  const em = raw.replace(/\s*@\s*/g, '@').match(/[\w.+-]+@[\w-]+(\.[\w-]+)+/);
  if (em) out.email = em[0].toLowerCase();
  Object.keys(out).forEach(k => { out[k] = String(out[k]).replace(/[|_]+/g, ' ').replace(/\s{2,}/g, ' ').trim(); if (!out[k]) delete out[k]; });
  return out;
}
/* 파일 → { got: 읽은 항목, img: 보관용 이미지 dataURL, text: 읽은 글자 } */
async function readDoc(file, say, parser, good) {
  file = await normalizeImage(file);
  let text = '', ocrSrc, store;
  if (isPdf(file)) {
    say('📄 PDF 여는 중...');
    const r = await pdfFirstPage(file); text = r.text; ocrSrc = r.canvas; store = canvasToStore(r.canvas);
  } else {
    const url = URL.createObjectURL(file), img = await loadImg(url);
    const c = document.createElement('canvas'); c.width = img.width; c.height = img.height; c.getContext('2d').drawImage(img, 0, 0);
    store = canvasToStore(c); ocrSrc = ocrCanvas(img); URL.revokeObjectURL(url);
  }
  if (!good(parser(text))) {
    if (typeof Tesseract === 'undefined') throw new Error('글자 인식 기능을 불러오지 못했습니다. 인터넷 연결을 확인해 주세요.');
    say('🔎 글자 읽는 중... (처음 한 번은 1분 정도 걸려요)');
    const res = await Tesseract.recognize(ocrSrc, 'kor+eng', { logger: m => { if (m.status === 'recognizing text') say(`🔎 글자 읽는 중... ${Math.round(m.progress * 100)}%`); } });
    text = res.data.text;
  }
  return { got: parser(text), img: store, text };
}
const readCert = (file, say) => readDoc(file, say, parseBizCert, g => Object.keys(g).length >= 3);
const toNum = v => { const n = Number(String(v == null ? '' : v).replace(/[^\d.-]/g, '')); return isFinite(n) ? Math.round(n) : 0; };
const won = n => (Number(n) || 0).toLocaleString('ko-KR');
function normDate(v) {
  const s = String(v || '').trim(); let m;
  if ((m = s.match(/(20\d{2})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})/))) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
  if ((m = s.match(/^(20\d{2})(\d{2})(\d{2})$/))) return `${m[1]}-${m[2]}-${m[3]}`;
  return s;
}

/* ---------- 세금계산서 글자 → 항목 ---------- */
const INV_LBL = [
  ['skip', '종\\s*사\\s*업\\s*장\\s*번\\s*호'],
  ['skip', '공\\s*급\\s*받\\s*는\\s*자'],
  ['skip', '공\\s*급\\s*가\\s*액'],
  ['skip', '공\\s*급\\s*자'],
  ['no', '등\\s*록\\s*번\\s*호'],
  ['name', '상\\s*호(?:\\s*\\(\\s*법\\s*인\\s*명\\s*\\))?'],
  ['ceo', '성\\s*명|대\\s*표\\s*자(?:\\s*명)?'],
  ['addr', '사\\s*업\\s*장(?:\\s*주\\s*소)?|주\\s*소'],
  ['type', '업\\s*태'],
  ['item', '[종중]\\s*[목묵]'],
  ['email', '이\\s*메\\s*일|전\\s*자\\s*우\\s*편'],
  ['skip', '작\\s*성\\s*일\\s*자|합\\s*계\\s*금\\s*액|세\\s*액|수\\s*정\\s*사\\s*유|비\\s*고|품\\s*목|규\\s*격|수\\s*량|단\\s*가']
];
const INV_ALL = INV_LBL.map(x => '(' + x[1] + ')').join('|');
const AP_RE = /(\d{8})\s*-\s*(\d{8})\s*-\s*(\d{8})/;
function parseInvoice(text) {
  let raw = String(text || '').replace(/[：;]/g, ':').replace(/\r/g, '').replace(/(\d)\.(\d{3})(?!\d)/g, '$1,$2');
  const lines = raw.split('\n').map(l => l.trim()).filter(Boolean);
  const flat = raw.replace(/\s+/g, '');
  const o = {};
  const kflat = flat.replace(/수정사유/g, '');
  o.kind = /수정세금계산서|수정발급|\(수정\)/.test(kflat) ? '수정세금계산서' : /영세율/.test(flat) ? '영세율세금계산서' : /세금계산서/.test(flat) ? '세금계산서' : /계산서/.test(flat) ? '계산서(면세)' : '세금계산서';
  const ap = raw.match(AP_RE); if (ap) o.approvalNo = ap.slice(1, 4).join('-');
  const noAp = raw.replace(new RegExp(AP_RE.source, 'g'), ' ');
  const nos = [...new Set([...noAp.matchAll(/(\d{3})\s*[-–—~]\s*(\d{2})\s*[-–—~]\s*(\d{5})/g)].map(m => `${m[1]}-${m[2]}-${m[3]}`))];
  // 공급자(왼쪽)·공급받는자(오른쪽) 칸: 같은 이름표가 나온 순서대로
  const vals = { name: [], ceo: [], addr: [], type: [], item: [], email: [] };
  lines.forEach(l => {
    const re = new RegExp(INV_ALL, 'g'), hits = []; let m;
    while ((m = re.exec(l))) {
      const gi = m.slice(1).findIndex(x => x !== undefined);
      hits.push({ k: INV_LBL[gi][0], s: m.index, e: m.index + m[0].length });
      if (!m[0].length) re.lastIndex++;
    }
    hits.forEach((h, i) => {
      if (!vals[h.k]) return;
      const v = l.slice(h.e, i + 1 < hits.length ? hits[i + 1].s : l.length)
        .replace(/\d{3}\s*-\s*\d{2}\s*-\s*\d{5}/g, '').replace(/^[\s:.|)\]]+|[\s:|(\[]+$/g, '').trim();
      vals[h.k].push(v);
    });
  });
  const side = i => ({
    no: nos[i] || '', name: vals.name[i] || '', ceo: ((vals.ceo[i] || '').split(/\s{2,}|\d|\(/)[0] || '').trim(),
    addr: vals.addr[i] || '', type: vals.type[i] || '', item: vals.item[i] || '',
    email: ((vals.email[i] || '').replace(/\s*@\s*/g, '@').match(/[\w.+-]+@[\w-]+(?:\.[\w-]+)+/) || [''])[0].toLowerCase()
  });
  o.sup = side(0); o.buy = side(1);
  if (!o.sup.name || !o.buy.name) {   // '상호' 글자가 깨져 읽힌 경우: '성명' 바로 앞 글자를 상호로
    const names = [];
    lines.forEach(l => {
      if (names.length >= 2) return;
      for (const m of l.matchAll(/(.*?)(?:성\s*명|대\s*표\s*자)\s*:?\s*[가-힣]{2,4}/g)) {
        let t = m[1].replace(/[고공]\s*급\s*(받\s*는\s*)?자|상\s*호|\(?\s*법\s*인\s*명\s*\)?|[|:]/g, ' ').replace(/\s{2,}/g, ' ').trim();
        const w = t.split(' ');
        if (w.length >= 2 && w[0].length <= 2 && !/주|㈜|유|합/.test(w[0])) w.shift();
        t = w.join(' ').trim(); if (t) names.push(t);
      }
    });
    if (!o.sup.name && names[0]) o.sup.name = names[0];
    if (!o.buy.name && names[1]) o.buy.name = names[1];
  }
  const mails = [...raw.replace(/\s*@\s*/g, '@').matchAll(/[\w.+-]+@[\w-]+(?:\.[\w-]+)+/g)].map(m => m[0].toLowerCase());
  if (!o.sup.email && !o.buy.email && mails.length >= 2) { o.sup.email = mails[0]; o.buy.email = mails[1]; }
  else if (!o.buy.email && mails.length) o.buy.email = mails.find(x => x !== o.sup.email) || '';
  // 작성일자
  const dateRe = /(20\d{2})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})/g;
  const wi = noAp.search(/작\s*성\s*일\s*자/), ds = [...noAp.matchAll(dateRe)];
  const d = ds.find(x => wi >= 0 && x.index > wi) || ds[0];
  if (d) o.date = `${d[1]}-${d[2].padStart(2, '0')}-${d[3].padStart(2, '0')}`;
  else if (ap) o.date = normDate(ap[1]);
  // 금액: '세액 ≈ 공급가액의 10%' 인 짝 중 가장 큰 것
  const nums = [...noAp.replace(dateRe, ' ').matchAll(/-?\d{1,3}(?:,\d{3})+/g)].map(m => toNum(m[0]));
  let best = null;
  nums.forEach(s => nums.forEach(t => { if (Math.abs(s) >= 1000 && Math.abs(t - s / 10) <= 1 && (!best || Math.abs(s) > Math.abs(best.s))) best = { s, t }; }));
  if (best) { o.supply = best.s; o.tax = best.t; }
  else if (nums.length) { o.supply = Math.max(...nums); o.tax = 0; }
  o.total = (o.supply || 0) + (o.tax || 0);
  const rc = [...raw.matchAll(/(영\s*수|청\s*구)\s*[)\]]?\s*함/g)].map(m => m[1].replace(/\s/g, ''));
  const r1 = rc.includes('영수'), r2 = rc.includes('청구');
  o.receipt = r1 && !r2 ? '영수' : r2 && !r1 ? '청구' : '';
  const its = [];
  lines.forEach(l => { const m = l.match(/^(\d{1,2})\s*(\d{2}|\s\d)\s+([가-힣A-Za-z(][^\d,]{1,40}?)\s+-?[\d,]+/); if (m) its.push(m[3].trim().replace(/\s+(식|개|EA|ea|SET|set|M|m|㎡|본|조|대|매)$/, '')); });
  o.items = [...new Set(its)].slice(0, 5).join(', ');
  return o;
}
const invGood = g => !!(g.sup && (g.sup.no || g.buy.no) && (g.total || g.supply));
const readInvoice = (file, say) => readDoc(file, say, parseInvoice, invGood);
window.OCR = { readCert, readInvoice, parseBizCert, parseInvoice, fmtBizNo, digits };
})();
