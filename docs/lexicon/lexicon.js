(() => {
  const controls=document.getElementById('lex-controls'); if(!controls)return;
  const q=document.getElementById('lex-q'), section=document.getElementById('lex-section'), alpha=document.getElementById('lex-alpha'), sort=document.getElementById('lex-sort'), count=document.getElementById('lex-count'), doc=document.getElementById('lex-document'), results=document.getElementById('lex-results');
  const nodes=[...doc.children], locale=document.documentElement.lang;
  const fold=s=>s.normalize('NFKD').replace(/\p{M}/gu,'').toLocaleLowerCase(locale);
  const letter=e=>(fold(e.dataset.term||'').match(/[\p{L}\p{N}]/u)||['#'])[0].toLocaleUpperCase(locale);
  let sec='0';const records=nodes.map(e=>{if(/^section-\d+$/.test(e.id))sec=e.id.split('-')[1];const p=document.createComment(e.id);e.before(p);return {e,p,sec:e.dataset.section||sec,entry:e.hasAttribute('data-entry'),search:fold(e.id+' '+e.textContent)};});
  const entries=records.filter(r=>r.entry);
  [...new Set(entries.map(r=>letter(r.e)))].sort((a,b)=>a.localeCompare(b,locale)).forEach(l=>{const op=document.createElement('option');op.value=l;op.textContent=l;alpha.append(op);});
  const reset=()=>{q.value='';section.value='';alpha.value='';sort.setAttribute('aria-pressed','false');};
  function update(){const words=fold(q.value.trim()).split(/\s+/).filter(Boolean);const sorted=sort.getAttribute('aria-pressed')==='true';const active=words.length||section.value||alpha.value||sorted;
    if(!active){records.forEach(({e,p})=>p.after(e));doc.hidden=false;results.hidden=true;count.textContent=count.dataset.label+': '+entries.length;}
    else{doc.hidden=true;results.hidden=false;const matches=records.filter(r=>(r.entry||(!alpha.value&&!sorted&&(words.length||section.value)))&&words.every(w=>r.search.includes(w))&&(!section.value||r.sec===section.value)&&(!alpha.value||letter(r.e)===alpha.value));const set=new Set(matches);records.forEach(r=>{if(!set.has(r))r.p.after(r.e);});if(sorted)matches.sort((a,b)=>a.e.dataset.term.localeCompare(b.e.dataset.term,locale));matches.forEach(r=>results.append(r.e));const n=matches.filter(r=>r.entry).length,ctx=matches.length-n;count.textContent=matches.length?count.dataset.label+': '+n+(ctx?' + '+ctx:''):count.dataset.empty;}
    sort.textContent=sorted?sort.dataset.source:sort.dataset.alpha;
  }
  function reveal(){let id;try{id=decodeURIComponent(location.hash.slice(1));}catch{return;}const target=document.getElementById(id);if(target&&target!==controls){reset();update();target.scrollIntoView({block:'start'});}}
  [q,section,alpha].forEach(el=>el.addEventListener(el===q?'input':'change',update));sort.addEventListener('click',()=>{sort.setAttribute('aria-pressed',String(sort.getAttribute('aria-pressed')!=='true'));update();});
  document.querySelectorAll('[data-lang]').forEach(a=>a.addEventListener('click',()=>{const h=location.hash;a.hash=/^#(?:m-|t-|c-|post-|editorial-|section-)/.test(h)?h:'';}));window.addEventListener('hashchange',reveal);controls.hidden=false;update();if(location.hash)requestAnimationFrame(reveal);
})();
