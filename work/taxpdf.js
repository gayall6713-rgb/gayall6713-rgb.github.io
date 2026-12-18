/* 세무사 사무실 급여대장·사업소득지급대장 PDF 읽기
   pdf.js로 글자와 위치를 읽고, 머리글(항목 이름) 바로 아래에 있는 숫자를 그 항목 금액으로 맞춥니다.
   TaxPdf.read(file) → {kind:'급여대장', ym, payDate, rows:[{empNo,name,hireDate,leaveDate,pays:{},deds:{},gross,dedTotal,net}], total}
                     또는 {kind:'사업소득', ym, rows:[{name,code,ym,date,gross,rate,tax,local,net}], total} */
(function(){
// ---- 세무사 급여대장·사업소득지급대장 PDF 읽기 (pdf.js 글자 위치로 표 칸 맞추기) ----
function prWords(items){
  const it = items.filter(t => t.s && t.s.trim()).map(t => ({x0:t.x0, x1:t.x1, y:t.y, s:t.s.trim()})).sort((a,b) => b.y-a.y || a.x0-b.x0);
  const lines = [];
  it.forEach(t => { let L = lines.find(l => Math.abs(l.y - t.y) < 2); if(!L){ L = {y:t.y, ch:[]}; lines.push(L); } L.ch.push(t); });
  lines.sort((a,b) => b.y-a.y);
  lines.forEach(L => {
    L.ch.sort((a,b) => a.x0-b.x0); const ws = [];
    L.ch.forEach(c => { const w = ws[ws.length-1]; if(w && c.x0 - w.x1 < 1.2){ w.s += c.s; w.x1 = Math.max(w.x1, c.x1); } else ws.push({x0:c.x0, x1:c.x1, s:c.s}); });
    // "2 5,200"처럼 숫자가 둘로 갈라진 경우 붙이기
    for(let i = ws.length-2; i >= 0; i--){ const a = ws[i], b = ws[i+1]; if(/^-?\d{1,2}$/.test(a.s) && /^\d[\d,]*$/.test(b.s) && b.x0 - a.x1 < 4 && a.x0 > 100){ a.s += b.s; a.x1 = b.x1; ws.splice(i+1,1); } }
    ws.forEach(w => w.cx = (w.x0+w.x1)/2);
    L.w = ws; L.t = ws.map(w => w.s).join('');
  });
  return lines;
}
const prNum = s => /^-?[\d,]+$/.test(s) && /\d/.test(s) ? Number(s.replace(/,/g,'')) : null;
const prNear = (labels, cx) => { let b = null, d = 1e9; labels.forEach(l => { const k = Math.abs(l.cx - cx); if(k < d){ d = k; b = l; } }); return d < 45 ? b : null; };
const PR_DED = /연금|보험|소득세|정산|가불|상환|공제|요양|기타공제|대출|조합비|회비/;
function prParsePayroll(pages){
  const out = {kind:'급여대장', ym:'', payDate:'', rows:[], total:null, labels:[]};
  pages.forEach(items => {
    const lines = prWords(items);
    const all = lines.map(l => l.t).join('\n');
    let m = all.match(/귀속:?(\d{4})년(\d{1,2})월/); if(m) out.ym = m[1]+'-'+m[2].padStart(2,'0');
    m = all.match(/지급:?(\d{4})년(\d{1,2})월(\d{1,2})일/); if(m) out.payDate = `${m[1]}-${m[2].padStart(2,'0')}-${m[3].padStart(2,'0')}`;
    const iA = lines.findIndex(l => /사원번호/.test(l.t)), iB = lines.findIndex(l => /^입사일/.test(l.t)), iC = lines.findIndex(l => /^퇴사일/.test(l.t));
    if(iA < 0 || iB < 0 || iC < 0) return;
    const SKIP = /^(사원번호|성명|성|명|입사일|직급|직|급|퇴사일|부서|부|서|영수인)$/;
    const lab = [iA,iB,iC].map(i => lines[i].w.filter(w => w.x0 > 100 && !SKIP.test(w.s)));
    lab.forEach(ls => ls.forEach(l => { if(!out.labels.includes(l.s)) out.labels.push(l.s); }));
    const lh = (lines[iA].y - lines[iC].y) / 2 || 12.2;
    let cur = null, base = 0;
    const fin = () => { if(cur) out.rows.push(cur); cur = null; };
    for(let i = iC+1; i < lines.length; i++){
      const L = lines[i], first = L.w[0];
      const isTot = /합계\(/.test(L.t);
      if(first && first.x1 < 60 && /^\d{1,6}$/.test(first.s) && L.w[1] && !prNum(L.w[1].s)){
        fin(); cur = {empNo:first.s, name:L.w[1].s, hireDate:'', leaveDate:'', position:'', dept:'', pays:{}, deds:{}, gross:0, dedTotal:0, net:0}; base = L.y;
      } else if(!cur && !isTot && !L.w.some(w => prNum(w.s)!==null)) continue;
      let k = cur ? Math.round((base - L.y)/lh) : -1;
      if(isTot || k > 2 || k < 0){
        fin();
        if(isTot || (out.totalStart = out.totalStart || L.y)){ /* 합계 구역 */ }
        // 합계 줄 처리
        const tb = out.totalStart || L.y, tk = Math.round((tb - L.y)/lh);
        if(tk >= 0 && tk <= 2){ out.total = out.total || {pays:{}, deds:{}, gross:0, dedTotal:0, net:0}; prPut(out.total, L, lab[tk], true); }
        const mm = L.t.match(/합계\((\d+)명\)/); if(mm && out.total) out.total.n = +mm[1];
        continue;
      }
      prPut(cur, L, lab[k], false, k);
    }
    fin();
  });
  return out;
}
function prPut(row, L, labels, tot, k){
  L.w.forEach(w => {
    if(!tot && w.x1 < 62){ if(/^\d{4}-\d{2}-\d{2}$/.test(w.s)){ if(k===1) row.hireDate = w.s; else if(k===2) row.leaveDate = w.s; } return; }
    if(!tot && w.x0 >= 62 && w.x1 < 110 && k){ if(k===1) row.position = w.s; else if(k===2) row.dept = w.s; return; }
    const v = prNum(w.s); if(v===null) return;
    const l = prNear(labels, w.cx); if(!l) return;
    if(/^지급합계/.test(l.s)) row.gross = v; else if(/^공제합계/.test(l.s)) row.dedTotal = v; else if(/차인지급/.test(l.s)) row.net = v;
    else if(PR_DED.test(l.s)) row.deds[l.s] = v; else row.pays[l.s] = v;
  });
}
function prParseBiz(pages){
  const out = {kind:'사업소득', ym:'', rows:[], total:null};
  pages.forEach(items => {
    const lines = prWords(items);
    const iB = lines.findIndex(l => /^NO/.test(l.t) && /성명/.test(l.t)); if(iB < 0) return;
    const A = lines[iB-1], C = lines[iB+1];
    const lab = [A, lines[iB], C].map(l => l.w.filter(w => !/^(NO|코드|성명|영수인)$/.test(w.s)));
    const lh = A.y - lines[iB].y || 12;
    for(let i = iB+2; i < lines.length; i++){
      const L = lines[i], f = L.w[0];
      const isRow = f && f.x1 < 70 && /^\d{1,4}$/.test(f.s);
      const isTot = /총계/.test(L.t);
      if(!isRow && !isTot) continue;
      const r = {no:isTot?'':f.s, code:'', name:'', ym:'', date:'', gross:0, rate:0, tax:0, local:0, net:0, ins:0};
      if(isRow){ r.code = (L.w[1]||{}).s||''; r.name = (L.w[2]||{}).s||''; }
      [-1,0,1].forEach(d => {
        const LL = lines.find(x => Math.abs(x.y - (L.y + (-d)*lh)) < 3); if(!LL) return;
        LL.w.forEach(w => {
          if(/^\d{4}\.\d{2}$/.test(w.s)){ r.ym = w.s.replace('.','-'); return; }
          if(/^\d{4}\.\d{2}\.\d{2}$/.test(w.s)){ r.date = w.s.replace(/\./g,'-'); return; }
          const v = prNum(w.s); if(v===null || (d===0 && L.w.indexOf(w) < 3 && isRow)) return;
          const l = prNear(lab[d+1], w.cx); if(!l) return;
          if(/차인/.test(l.s)) r.net = v; else if(/지급액/.test(l.s)) r.gross = v; else if(/세율/.test(l.s)) r.rate = v; else if(/^소득세/.test(l.s)) r.tax = v;
          else if(/지방/.test(l.s)) r.local = v; else r.ins += v;
        });
      });
      if(isTot){ out.total = r; } else { out.rows.push(r); if(r.ym && !out.ym) out.ym = r.ym; }
    }
  });
  return out;
}
async function prPages(file){
  const lib = await import('https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.min.mjs');
  lib.GlobalWorkerOptions.workerSrc = 'https://cdn.jsdelivr.net/npm/pdfjs-dist@4.10.38/build/pdf.worker.min.mjs';
  const pdf = await lib.getDocument({data: await file.arrayBuffer()}).promise, pages = [];
  for(let n = 1; n <= pdf.numPages; n++){
    const p = await pdf.getPage(n), tc = await p.getTextContent();
    pages.push(tc.items.map(t => ({x0:t.transform[4], x1:t.transform[4] + t.width, y:t.transform[5], s:t.str})));
  }
  return pages;
}
async function read(file){
  const pages = await prPages(file);
  const txt = pages.map(p => prWords(p).map(l => l.t).join('\n')).join('\n');
  if(/사업소득/.test(txt)) return prParseBiz(pages);
  if(/급여대장/.test(txt) || /사원번호/.test(txt)) return prParsePayroll(pages);
  throw new Error('세무사 사무실 급여대장이나 사업소득지급대장 PDF가 아닌 것 같아요. (글자를 읽을 수 없는 스캔 PDF일 수도 있어요)');
}
window.TaxPdf = {read, parsePayroll: prParsePayroll, parseBiz: prParseBiz};
})();
