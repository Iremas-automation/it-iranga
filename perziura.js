/* Įrangos peržiūra (#perziura): filtrai, rodikliai, diagramos ir lentelė.
   Duomenys tie patys, kuriuos įkelia app.js (window.APP.items()). Paspaudus diagramos stulpelį jis tampa filtru. */
{
const A = window.APP, $ = id => document.getElementById(id), esc = A.esc;
const STATUS = ['Naudojamas','IT sandėlyje','Remonte','Laukia nurašymo','Nurašytas','Nerastas'];
const NOW_Y = new Date().getFullYear();
const DIMS = {
  org:  {t:'Organizacija', get:it => it.Org || '(nenurodyta)'},
  typ:  {t:'Tipas',        get:it => A.typeOf(it)},
  st:   {t:'Būsena',       get:it => it.Busena || 'Naudojamas'},
  who:  {t:'Atsakingas',   get:it => it.Atsakingas || '(nenurodyta)'},
  year: {t:'Pirkimo metai',get:it => yearOf(it) || '(nežinoma)'}
};
const yearOf = it => { const y = String(it.KapData||'').slice(0,4); return /^\d{4}$/.test(y) ? y : ''; };
const COLS = [
  ['Kodas','Nr.', it=>it.Kodas],
  ['typ','Tipas', it=>A.typeOf(it)],
  ['Aprasas','Daiktas', it=>it.Aprasas],
  ['who','Atsakingas', it=>it.Atsakingas],
  ['org','Organizacija', it=>it.Org],
  ['st','Būsena', it=>it.Busena],
  ['KapData','Pirkimo data', it=>String(it.KapData||'').slice(0,10)],
  ['Turtas','Turto nr.', it=>it.Turtas]
];
const PAGE = 50;
let F = {q:'', org:'', typ:'', st:'', who:'', y1:'', y2:''}, sort = {k:'Kodas', dir:1}, shown = PAGE, built = false;

/* ---------- Filtravimas ---------- */
function match(it, skip){
  if(F.org && skip!=='org' && DIMS.org.get(it)!==F.org) return false;
  if(F.typ && skip!=='typ' && DIMS.typ.get(it)!==F.typ) return false;
  if(F.st && skip!=='st' && DIMS.st.get(it)!==F.st) return false;
  if(F.who && skip!=='who' && DIMS.who.get(it)!==F.who) return false;
  if((F.y1 || F.y2) && skip!=='year'){ const y = yearOf(it); if(!y || (F.y1 && y<F.y1) || (F.y2 && y>F.y2)) return false; }
  if(F.q){ const q = F.q.toLowerCase(); if(![it.Kodas,it.Turtas,it.InvNr,it.Aprasas,it.Atsakingas,it.SerijosNr,it.Pastabos,A.typeOf(it)].some(v=>String(v||'').toLowerCase().includes(q))) return false; }
  return true;
}
const countBy = (rows, get) => { const m = new Map(); for(const r of rows){ const k = get(r); m.set(k, (m.get(k)||0)+1); } return m; };

/* ---------- Karkasas ---------- */
function build(){
  $('v-perz').innerHTML = `
  <div class="pz-head"><div><h1>Įrangos peržiūra</h1><p class="note" id="pz-sum"></p></div>
    <div class="pz-tools"><button id="pz-csv">Atsisiųsti CSV</button></div></div>
  <div class="pz-filters">
    <input id="pz-q" type="search" placeholder="Paieška: nr., daiktas, darbuotojas, serijos nr." aria-label="Paieška" autocomplete="off">
    <select id="pz-org" aria-label="Organizacija"></select>
    <select id="pz-typ" aria-label="Tipas"></select>
    <select id="pz-st" aria-label="Būsena"></select>
    <input id="pz-who" list="pz-people" placeholder="Atsakingas" aria-label="Atsakingas" autocomplete="off"><datalist id="pz-people"></datalist>
    <div class="pz-yr"><select id="pz-y1" aria-label="Pirkta nuo metų"></select><span>–</span><select id="pz-y2" aria-label="Pirkta iki metų"></select></div>
  </div>
  <div class="pz-chips" id="pz-chips"></div>
  <div class="pz-kpi" id="pz-kpi"></div>
  <div class="pz-grid">
    <section class="pz-card"><h3>Pagal tipą</h3><div id="ch-typ" class="hb"></div></section>
    <section class="pz-card"><h3>Pagal būseną</h3><div id="ch-st" class="hb"></div></section>
    <section class="pz-card pz-span"><h3>Pagal pirkimo metus</h3><div id="ch-year" class="vb"></div><p class="note pz-foot">Paspauskite metus, kad filtruotumėte. Paspaudus du kartus parenkamas intervalas.</p></section>
    <section class="pz-card"><h3>Pagal organizaciją</h3><div id="ch-org" class="hb"></div></section>
    <section class="pz-card"><h3>Daugiausia įrangos turi</h3><div id="ch-who" class="hb"></div></section>
  </div>
  <section class="pz-card pz-tbl">
    <div class="pz-tblhead"><h3 id="pz-tcnt">Įranga</h3></div>
    <div class="pz-scroll"><table><thead><tr>${COLS.map(([k,t])=>`<th><button data-sort="${k}">${t}<span class="ar"></span></button></th>`).join('')}</tr></thead><tbody id="pz-body"></tbody></table></div>
    <p style="text-align:center"><button id="pz-more" hidden>Rodyti daugiau</button></p>
  </section>
  <div id="pz-tip" role="tooltip" hidden></div>`;
  const on = (id, ev, k, f = v=>v) => $(id)[ev] = e => { F[k] = f(e.target.value); shown = PAGE; render(); };
  on('pz-q','oninput','q', v=>v.trim()); on('pz-org','onchange','org'); on('pz-typ','onchange','typ'); on('pz-st','onchange','st');
  on('pz-who','onchange','who', v=>v.trim()); on('pz-y1','onchange','y1'); on('pz-y2','onchange','y2');
  $('pz-csv').onclick = csv;
  $('pz-more').onclick = () => { shown += PAGE; table(rowsNow); };
  $('v-perz').querySelector('thead').onclick = e => { const b = e.target.closest('[data-sort]'); if(!b) return; const k = b.dataset.sort; sort = {k, dir: sort.k===k ? -sort.dir : 1}; table(rowsNow); };
  $('pz-body').onclick = e => { const r = e.target.closest('tr[data-t]'); if(r) A.openItem(r.dataset.t); };
  $('pz-body').onkeydown = e => { const r = e.target.closest('tr[data-t]'); if(r && e.key==='Enter') A.openItem(r.dataset.t); };
  $('pz-chips').onclick = e => { const b = e.target.closest('[data-clr]'); if(!b) return; const k = b.dataset.clr; if(k==='all') F = {q:'',org:'',typ:'',st:'',who:'',y1:'',y2:''}; else if(k==='year'){ F.y1=''; F.y2=''; } else F[k]=''; shown = PAGE; render(); };
  $('pz-kpi').onclick = e => { const b = e.target.closest('[data-st]'); if(!b) return; F.st = F.st===b.dataset.st ? '' : b.dataset.st; shown = PAGE; render(); };
  for(const id of ['ch-typ','ch-st','ch-org','ch-who','ch-year']){
    const el = $(id);
    el.onclick = e => { const b = e.target.closest('[data-k]'); if(!b) return; pick(id.slice(3), b.dataset.k); };
    el.onmousemove = e => { const b = e.target.closest('[data-k]'); tip(b, e); };
    el.onmouseleave = () => tip(null);
  }
  built = true;
}
function pick(dim, k){
  if(dim==='year'){
    if(k==='(nežinoma)') return;
    if(F.y1 && F.y1===F.y2 && F.y1!==k){ const [a,b] = [F.y1,k].sort(); F.y1=a; F.y2=b; }
    else if(F.y1===k && F.y2===k){ F.y1=''; F.y2=''; }
    else { F.y1=k; F.y2=k; }
  } else F[dim] = F[dim]===k ? '' : k;
  shown = PAGE; render();
}
function tip(b, e){
  const t = $('pz-tip'); if(!b){ t.hidden = true; return; }
  t.innerHTML = `<b>${esc(b.dataset.k)}</b><br>${b.dataset.n} vnt. · ${b.dataset.p}%`;
  t.hidden = false; const w = t.offsetWidth;
  t.style.left = Math.min(e.clientX + 14, innerWidth - w - 8) + 'px'; t.style.top = (e.clientY + 16) + 'px';
}

/* ---------- Atvaizdavimas ---------- */
let rowsNow = [];
function opts(id, vals, all, cur, withCnt){
  $(id).innerHTML = `<option value="">${all}</option>` + vals.map(([v,n])=>`<option value="${esc(v)}"${v===cur?' selected':''}>${esc(v)}${withCnt?` (${n})`:''}</option>`).join('');
}
function render(){
  if(!built) build();
  const items = A.items(), rows = items.filter(it=>match(it));
  rowsNow = rows;
  const sorted = m => [...m].sort((a,b)=>b[1]-a[1] || String(a[0]).localeCompare(String(b[0]),'lt'));
  opts('pz-org', sorted(countBy(items.filter(i=>match(i,'org')), DIMS.org.get)), 'Visos organizacijos', F.org, true);
  opts('pz-typ', sorted(countBy(items.filter(i=>match(i,'typ')), DIMS.typ.get)), 'Visi tipai', F.typ, true);
  const stc = countBy(items.filter(i=>match(i,'st')), DIMS.st.get);
  opts('pz-st', STATUS.filter(s=>stc.get(s)).map(s=>[s,stc.get(s)]), 'Visos būsenos', F.st, true);
  const years = [...new Set(items.map(yearOf).filter(Boolean))].sort();
  opts('pz-y1', years.map(y=>[y]), 'Pirkta nuo', F.y1); opts('pz-y2', years.map(y=>[y]), 'iki (metai)', F.y2);
  if($('pz-q').value.trim()!==F.q) $('pz-q').value = F.q;
  if($('pz-who').value.trim()!==F.who) $('pz-who').value = F.who;
  $('pz-people').innerHTML = [...new Set(items.map(i=>i.Atsakingas).filter(Boolean))].sort((x,y)=>x.localeCompare(y,'lt')).map(p=>`<option value="${esc(p)}">`).join('');

  const active = [['q','Paieška',F.q],['org','Organizacija',F.org],['typ','Tipas',F.typ],['st','Būsena',F.st],['who','Atsakingas',F.who],
    ['year','Metai',F.y1||F.y2 ? (F.y1===F.y2 ? F.y1 : `${F.y1||'…'}–${F.y2||'…'}`) : '']].filter(x=>x[2]);
  $('pz-chips').innerHTML = active.map(([k,t,v])=>`<button class="chip" data-clr="${k}" aria-label="Pašalinti filtrą ${esc(t)}">${esc(t)}: <b>${esc(v)}</b> <span aria-hidden="true">×</span></button>`).join('')
    + (active.length>1 ? `<button class="chip clr" data-clr="all">Išvalyti viską</button>` : '');
  $('pz-sum').textContent = active.length ? `Atrinkta ${rows.length} iš ${items.length} įrenginių` : `Visi ${items.length} įrenginiai`;

  kpis(rows);
  bars('ch-typ', 'typ', top(countBy(items.filter(i=>match(i,'typ')), DIMS.typ.get), 10), F.typ);
  const st = countBy(items.filter(i=>match(i,'st')), DIMS.st.get);
  bars('ch-st', 'st', STATUS.filter(s=>st.get(s)).map(s=>[s, st.get(s)]), F.st, true);
  bars('ch-org', 'org', sorted(countBy(items.filter(i=>match(i,'org')), DIMS.org.get)), F.org);
  bars('ch-who', 'who', top(countBy(items.filter(i=>match(i,'who') && i.Atsakingas && !/sandėl/i.test(i.Atsakingas)), DIMS.who.get), 10, false), F.who);
  cols(items.filter(i=>match(i,'year')));
  table(rows);
}
function top(m, n, other = true){
  const s = [...m].sort((a,b)=>b[1]-a[1]); if(s.length<=n) return s;
  const head = s.slice(0, n); if(!other) return head;
  return [...head, ['Kiti', s.slice(n).reduce((a,[,v])=>a+v,0), true]];
}
function kpis(rows){
  const c = countBy(rows, DIMS.st.get), n = s => c.get(s)||0;
  const ys = rows.map(yearOf).filter(Boolean).map(Number), old = ys.filter(y=>NOW_Y - y >= 5).length;
  const avg = ys.length ? (ys.reduce((a,y)=>a + (NOW_Y - y), 0) / ys.length) : 0;
  const tile = (lbl, val, sub, st) => `<${st?`button data-st="${esc(st)}" aria-pressed="${F.st===st}"`:'div'} class="kpi${st&&F.st===st?' on':''}"><span class="kl">${lbl}</span><span class="kv">${val}</span><span class="ks">${sub}</span></${st?'button':'div'}>`;
  const pct = v => rows.length ? Math.round(v*100/rows.length)+'% visos' : '';
  $('pz-kpi').innerHTML = [
    tile('Viso įrenginių', rows.length, `${countBy(rows, DIMS.typ.get).size} tipai`),
    tile('Naudojami', n('Naudojamas'), pct(n('Naudojamas')), 'Naudojamas'),
    tile('IT sandėlyje', n('IT sandėlyje'), pct(n('IT sandėlyje')), 'IT sandėlyje'),
    tile('Laukia nurašymo', n('Laukia nurašymo'), n('Remonte') ? `${n('Remonte')} remonte` : pct(n('Laukia nurašymo')), 'Laukia nurašymo'),
    tile('Senesni nei 5 m.', old, ys.length ? `vid. amžius ${avg.toFixed(1).replace('.',',')} m.` : '')
  ].join('');
}
function bars(id, dim, data, sel, status){
  const max = Math.max(1, ...data.map(d=>d[1])), tot = data.reduce((a,d)=>a+d[1],0);
  $(id).innerHTML = data.length ? data.map(([k,v,isOther])=>{
    const p = tot ? Math.round(v*1000/tot)/10 : 0;
    const cls = (sel && sel!==k ? ' dim' : '') + (sel===k ? ' sel' : '');
    const lbl = status ? `<span class="st ${esc(k)}">${esc(k)}</span>` : esc(k);
    return isOther ? `<div class="row oth" data-k="${esc(k)}" data-n="${v}" data-p="${String(p).replace('.',',')}"><span class="l">${lbl}</span><span class="tr"><span class="b" style="width:${v/max*100}%"></span></span><span class="v">${v}</span></div>`
      : `<button class="row${cls}" data-k="${esc(k)}" data-n="${v}" data-p="${String(p).replace('.',',')}" aria-pressed="${sel===k}"><span class="l">${lbl}</span><span class="tr"><span class="b" style="width:${v/max*100}%"></span></span><span class="v">${v}</span></button>`;
  }).join('') : '<p class="note">Nėra duomenų.</p>';
}
function cols(rows){
  const m = countBy(rows, it=>yearOf(it)); const unk = m.get('')||0; m.delete('');
  const ys = [...m.keys()].map(Number); if(!ys.length){ $('ch-year').innerHTML = '<p class="note">Nėra duomenų.</p>'; return; }
  const lo = Math.min(...ys), hi = Math.max(...ys), data = [];
  for(let y=lo; y<=hi; y++) data.push([String(y), m.get(String(y))||0]);
  const max = Math.max(1, ...data.map(d=>d[1])), tot = rows.length;
  const inSel = y => (F.y1||F.y2) && (!F.y1 || y>=F.y1) && (!F.y2 || y<=F.y2);
  const step = data.length > 16 ? (data.length > 28 ? 5 : 2) : 1;
  $('ch-year').innerHTML = `<div class="cols${data.length>12?' many':''}">${data.map(([y,v],i)=>`<button class="col${(F.y1||F.y2) && !inSel(y)?' dim':''}${inSel(y)?' sel':''}${NOW_Y-+y>=5?' old':''}" data-k="${y}" data-n="${v}" data-p="${tot?String(Math.round(v*1000/tot)/10).replace('.',','):0}" aria-label="${y}: ${v}">
      <span class="cv">${v||''}</span><span class="cb" style="height:${v/max*100}%"></span><span class="cy">${(i%step===0) ? (step>1 ? y : `’${y.slice(2)}`) : ''}</span></button>`).join('')}</div>`
    + `<p class="note pz-leg"><span class="sw old"></span> 5 m. ir senesni <span class="sw"></span> naujesni${unk?` · data nežinoma: ${unk}`:''}</p>`;
}
function table(rows){
  const c = COLS.find(x=>x[0]===sort.k) || COLS[0], g = c[2];
  const s = [...rows].sort((a,b)=>sort.dir * String(g(a)||'\uffff').localeCompare(String(g(b)||'\uffff'),'lt',{numeric:true}));
  const r = s.slice(0, shown);
  $('pz-tcnt').textContent = `Įranga (${rows.length})`;
  for(const b of $('v-perz').querySelectorAll('[data-sort]')){ const on = b.dataset.sort===sort.k; b.querySelector('.ar').textContent = on ? (sort.dir>0?' ▲':' ▼') : ''; b.closest('th').setAttribute('aria-sort', on ? (sort.dir>0?'ascending':'descending') : 'none'); }
  $('pz-body').innerHTML = r.length ? r.map(it=>`<tr data-t="${esc(it.Kodas)}" tabindex="0">
    <td class="kd">${esc(it.Kodas)}</td><td class="ty2"><b>${esc(A.typeOf(it))}</b></td><td class="ds">${esc(it.Aprasas)}</td><td>${esc(it.Atsakingas||'—')}</td><td>${esc(it.Org)}</td>
    <td><span class="st ${esc(it.Busena)}">${esc(it.Busena)}</span></td><td class="nw">${esc(String(it.KapData||'').slice(0,10))}</td><td class="nw">${esc(it.Turtas)}</td></tr>`).join('')
    : `<tr><td colspan="${COLS.length}" class="note">Pagal pasirinktus filtrus nieko nerasta.</td></tr>`;
  $('pz-more').hidden = rows.length <= shown;
  $('pz-more').textContent = `Rodyti daugiau (rodoma ${r.length} iš ${rows.length})`;
}
function csv(){
  const q = v => { v = String(v ?? ''); return /[;"\n]/.test(v) ? `"${v.replace(/"/g,'""')}"` : v; };
  const head = ['Įrenginio nr.','Tipas','Daiktas','Atsakingas','Organizacija','Būsena','Pirkimo data','Turto nr.','Komentaras'];
  const lines = [head, ...rowsNow.map(it=>[it.Kodas, A.typeOf(it), it.Aprasas, it.Atsakingas, it.Org, it.Busena, String(it.KapData||'').slice(0,10), it.Turtas, it.Pastabos])].map(r=>r.map(q).join(';'));
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob(['\ufeff'+lines.join('\r\n')], {type:'text/csv;charset=utf-8'}));
  a.download = `IT_iranga_${new Date().toISOString().slice(0,10)}.csv`; a.click(); setTimeout(()=>URL.revokeObjectURL(a.href), 1000);
}

window.PERZ = { open(){ A.show('perz'); render(); } };
}
