/* 전화번호 하이픈 (업무관리·급여관리 공용)
   숫자만 적힌 번호 → 010-1234-5678, 02-123-4567, 031-123-4567, 0507-1234-5678, 1588-1234
   이름·메모·번호 두 개·가려진 번호(010****1234)·지역번호 없는 번호는 적힌 그대로 둠 */
(function(){
  function telFmt(v){
    const s = String(v ?? '');
    if(!/^[\d\-.()\s]*\d[\d\-.()]*$/.test(s)) return s;
    let d = s.replace(/\D/g,'');
    if(/^10\d{8}$/.test(d)) d = '0' + d;   // 엑셀에서 맨 앞 0이 빠진 휴대폰 번호
    const cut = (a, b) => [d.slice(0,a), d.slice(a,a+b), d.slice(a+b)].filter(Boolean).join('-');
    if(/^1[5-9]/.test(d)) return d.length <= 8 ? cut(4, 4) : s;
    if(d[0] !== '0') return s;
    if(d.startsWith('02')) return d.length <= 10 ? cut(2, d.length > 9 ? 4 : 3) : s;
    if(/^050\d/.test(d)) return d.length <= 12 ? cut(4, d.length === 11 ? 3 : 4) : s;
    if(d.length > 11) return s;
    return cut(3, d.startsWith('010') || d.length > 10 ? 4 : 3);
  }
  /* 입력 칸에 치는 동안 하이픈을 넣고, 커서는 치던 숫자 뒤에 그대로 둠 */
  function telInput(el){
    const v = el.value, out = telFmt(v); if(out === v) return;
    const pos = el.selectionStart ?? v.length, atEnd = pos >= v.length;
    let n = v.slice(0, pos).replace(/\D/g,'').length + (out.replace(/\D/g,'').length - v.replace(/\D/g,'').length);
    el.value = out;
    let p = 0; while(p < out.length && n > 0){ if(/\d/.test(out[p])) n--; p++; }
    if(atEnd) p = out.length;
    if(document.activeElement === el) el.setSelectionRange(p, p);
  }
  window.telFmt = telFmt; window.telInput = telInput;
})();
