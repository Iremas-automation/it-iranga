{
const C = window.APP_CONFIG || {};
const DEMO = !C.clientId;
const $ = id => document.getElementById(id);
const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const STATUS = ['Naudojamas','IT sandėlyje','Remonte','Laukia nurašymo','Nurašytas','Nerastas'];
const ACT = {
  perduoti: {type:'Perdavimas', title:'Perduoti kitam darbuotojui', status:'Naudojamas'},
  grazinti: {type:'Grąžinimas į sandėlį', title:'Grąžinti į IT', status:'IT sandėlyje'},
  nurasyti: {type:'Nurašymas', title:'Nurašyti', status:'Laukia nurašymo'}
};
const fmt = iso => { if(!iso) return 'data nežinoma'; const d = new Date(iso); return d.toLocaleDateString('lt-LT') + ' ' + d.toLocaleTimeString('lt-LT',{hour:'2-digit',minute:'2-digit'}); };
let items = [], current = null, action = null, user = '', TIPAI = {};
/* Tipas: iš tipai.json (pagal Kodą, paruošta iš inventorizacijos), kitaip spėjamas iš aprašo. */
const KW = [[/monitor/,'Monitorius'],[/daugiaf|kopijavimo|mfp/,'Multifunkcinis įrenginys'],[/spausd|printer|laserjet|plot/,'Spausdintuvas'],
  [/doko|dock/,'Doko stotelė'],[/ausin|headset|jabra/,'Ausinės'],[/planšet|plansete|galaxy tab|ipad|tab\b/,'Planšetė'],[/televiz|\btv\b/,'Televizorius'],
  [/projektor/,'Projektorius'],[/radijo|radiost|motorola/,'Radijo stotelė'],[/naikikl|shredder/,'Dokumentų naikiklis'],
  [/switch|komutator|modem|maršrutiz|router|mikrotik|tosibox/,'Tinklo įranga'],[/qnap|synology|nas\b|serveris|server/,'Serveris / NAS'],[/ups\b|apc\b/,'UPS / maitinimas'],
  [/telef|iphone|pixel|galaxy|xperia|samsung/,'Mobilusis telefonas'],[/stacionar|prodesk|optiplex|desktop/,'Stacionarus kompiuteris'],
  [/komp|latitude|vostro|precision|thinkpad|thinkbook|probook|elitebook|notebook|laptop|zenbook|xps/,'Nešiojamas kompiuteris']];
const typeOf = it => it.Tipas || TIPAI[it.Kodas] || (KW.find(([r])=>r.test(String(it.Aprasas||'').toLowerCase()))||[,'Kita'])[1];
async function loadTypes(){ try { const r = await fetch('tipai.json'); if(r.ok) TIPAI = await r.json(); } catch {} }

function toast(t){ const e=$('toast'); e.textContent=t; e.style.display='block'; clearTimeout(toast.h); toast.h=setTimeout(()=>e.style.display='none',3500); }
function show(v){ for(const s of document.querySelectorAll('main>section')) s.hidden = s.id !== 'v-'+v; $('boot').hidden = true; window.scrollTo(0,0);
  document.body.classList.toggle('wide', v==='perz'); $('t-home').classList.toggle('on', v!=='perz'); $('t-perz').classList.toggle('on', v==='perz'); }
const fromPerz = () => location.hash==='#perziura';

/* Laukų pavadinimai sutampa su SharePoint sąrašų schema (/sharepoint/sukurti_sarasus.ps1). */
const normItem = (f, id) => ({id, Kodas:f.Kodas||'', Org:f.Organizacija||'', Turtas:f.Turtas||'', TurtoKlase:f.TurtoKlase, KastuCentras:f.KastuCentras, Aprasas:f.Aprasas||f.Daiktas||'', Tipas:f.Tipas, TurtoRusis:f.TurtoRusis, InvNr:f.InvNr, SerijosNr:f.SerijosNr,
  Atsakingas:f.AtsakingasTekstas || (typeof f.Atsakingas==='string' ? f.Atsakingas : ''), Busena:f.Busena || statusOf(f.Komentarai), Vieta:f.Vieta, KapData:f.KapitalizacijosData || f.PirkimoData,
  NurasymoPriezastis:f.NurasymoPriezastis, Pastabos:f.Pastabos ?? stripStatus(f.Komentarai), Komentarai:f.Komentarai});
/* Minimalus sąrašas neturi Busena stulpelio: būsena rašoma Komentarai pradžioje, pvz. „Laukia nurašymo: ...“ */
function statusOf(k){ k = String(k||''); return STATUS.find(s=>s!=='Naudojamas' && k.toLowerCase().startsWith(s.toLowerCase())) || 'Naudojamas'; }
function stripStatus(k){ k = String(k||''); const s = statusOf(k); return s==='Naudojamas' ? k : k.slice(s.length).replace(/^[\s.:;,–-]+/,''); }
function withStatus(k, s){ const rest = stripStatus(k); return s==='Naudojamas' ? rest : [s, rest].filter(Boolean).join(': '); }
const normMove = (f, created, by) => ({Kodas:f.Kodas, Turtas:f.Turtas, Veiksmas:f.JudejimoTipas, IsKo:f.AnkstesnisAtsakingasTekstas, Kam:f.NaujasAtsakingasTekstas,
  Priezastis:f.Priezastis, when:f.JudejimoData || created || '', Atliko:by || f.Atliko || ''});
const byWhen = (a,b) => String(b.when).localeCompare(String(a.when));

/* ---------- Duomenų sluoksnis: SharePoint REST API (deleguotos SharePoint teisės AllSites.Read/Write) ---------- */
const SPROOT = `https://${C.siteHost}`;
const WEB = SPROOT + C.sitePath + '/_api/web';
const SCOPES = [`${SPROOT}/AllSites.Write`];
let msalApp, listIds = {}, cols = {};
const q = v => String(v).replace(/'/g,"''");

async function token(scopes = SCOPES){
  const account = msalApp.getActiveAccount();
  try { return (await msalApp.acquireTokenSilent({scopes, account})).accessToken; }
  catch(e){ await msalApp.acquireTokenRedirect({scopes, account}); throw e; }
}
/* sp('/lists?...') -> JSON (odata=nometadata). Kelias santykinis nuo .../_api/web arba pilnas URL. */
async function sp(path, opt = {}){
  const url = path.startsWith('http') ? path : WEB + path;
  const r = await fetch(url, {...opt, headers:{Authorization:'Bearer '+await token(opt.scopes), Accept:'application/json;odata=nometadata',
    'Content-Type':'application/json;odata=nometadata', ...(opt.headers||{})}});
  if(!r.ok){ let m = r.status+''; try{ const j = await r.json(); m += ' '+(j['odata.error']?.message?.value || j.error?.message?.value || j.error?.message || ''); }catch{} throw new Error(m); }
  if(r.status === 204) return null; const t = await r.text(); return t ? JSON.parse(t) : null;
}
async function pages(path){ let out=[], next=path; while(next){ const r=await sp(next); out=out.concat(r.value); next=r['odata.nextLink']; } return out; }
const spMove = x => normMove(SP.read(C.movementsList, x), x.Created, x.Author?.Title);

const SP = {
  async init(){
    const ls = await sp(`/lists?$select=Id,Title&$filter=Hidden eq false`);
    for(const l of ls.value) listIds[l.Title] = l.Id;
    for(const n of [C.equipmentList, C.movementsList]) if(listIds[n]) await this.loadCols(n);
  },
  async loadCols(n){
    const v = (await sp(`/lists(guid'${listIds[n]}')/fields?$select=InternalName,Title&$filter=Hidden eq false`)).value;
    cols[n] = {names:new Set(v.map(c=>c.InternalName)), byDisp:new Map(v.map(c=>[c.Title,c.InternalName])), list:v.map(c=>({name:c.InternalName, displayName:c.Title}))};
  },
  /* Sąrašai, sukurti „From Excel“, turi vidinius vardus field_1, field_2…: stulpelius atpažįstame ir pagal rodomą pavadinimą. */
  col(n, k){ const c = cols[n]; if(!c) return k; return c.names.has(k) ? k : c.byDisp.get(k); },
  read(n, f){ const c = cols[n]; if(!c) return f; const o = {...f}; for(const x of c.list) if(f[x.name]!==undefined && x.displayName!==x.name && o[x.displayName]===undefined) o[x.displayName] = f[x.name]; return o; },
  only(n, f){ const c = cols[n]; if(!c) return f; const has = k => !!this.col(n,k);
    return Object.fromEntries(Object.entries(f).filter(([k])=>has(k) && !(k==='Atsakingas' && has('AtsakingasTekstas')) && !(k==='Komentarai' && has('Busena'))).map(([k,v])=>[this.col(n,k),v])); },
  L(name){ const id = listIds[name]; if(!id) throw new Error(`SharePoint svetainėje nėra sąrašo „${name}“. Sukurkite jį (žr. Nustatymai).`); return `/lists(guid'${id}')/items`; },
  async all(){ return (await pages(this.L(C.equipmentList)+'?$top=5000')).map(x=>{ const f = this.read(C.equipmentList, x); return normItem({...f, Kodas:f.Kodas || f.Title}, String(x.Id)); }); },
  async history(t){
    const r = await pages(this.L(C.movementsList)+`?$select=*,Author/Title&$expand=Author&$filter=${this.col(C.movementsList,'Kodas')||'Kodas'} eq '${q(t)}'&$top=500`);
    return r.map(spMove).sort(byWhen);
  },
  async recent(){ return (await sp(this.L(C.movementsList)+'?$select=*,Author/Title&$expand=Author&$orderby=Created desc&$top=10')).value.map(spMove).sort(byWhen); },
  async move(it, m, eq){
    await sp(this.L(C.movementsList), {method:'POST', body:JSON.stringify(this.only(C.movementsList, m))});
    await sp(this.L(C.equipmentList)+`(${it.id})`, {method:'POST', headers:{'X-HTTP-Method':'MERGE','IF-MATCH':'*'}, body:JSON.stringify(this.only(C.equipmentList, eq))});
  },
  async add(f, m){
    const r = await sp(this.L(C.equipmentList), {method:'POST', body:JSON.stringify(this.only(C.equipmentList, f))});
    await sp(this.L(C.movementsList), {method:'POST', body:JSON.stringify(this.only(C.movementsList, m))});
    return String(r.Id);
  },
  async comment(it, eq){ await sp(this.L(C.equipmentList)+`(${it.id})`, {method:'POST', headers:{'X-HTTP-Method':'MERGE','IF-MATCH':'*'}, body:JSON.stringify(this.only(C.equipmentList, eq))}); }
};

/* ---------- DEMO: duomenys iš demo-data.json, nauji judėjimai tik šioje naršyklėje ---------- */
const store = { get(){ try{ return JSON.parse(localStorage.getItem('demoMoves2')||'[]'); }catch{ return []; } }, set(v){ try{ localStorage.setItem('demoMoves2', JSON.stringify(v)); }catch{} } };
let demo;
const kom = { get(){ try{ return JSON.parse(localStorage.getItem('demoKom')||'{}'); }catch{ return {}; } }, set(v){ try{ localStorage.setItem('demoKom', JSON.stringify(v)); }catch{} } };
const newStore = { get(){ try{ return JSON.parse(localStorage.getItem('demoNew')||'[]'); }catch{ return []; } }, set(v){ try{ localStorage.setItem('demoNew', JSON.stringify(v)); }catch{} } };
const DM = {
  async init(){ const r = await fetch('demo-data.json'); if(!r.ok) throw new Error('programa dar nesukonfigūruota: įrašykite clientId ir tenantId faile config.js (žr. README)'); demo = await r.json(); },
  async all(){
    const map = Object.fromEntries([...demo.iranga, ...newStore.get()].map((x,i)=>[x.Kodas, normItem(x, String(i))]));
    for(const m of store.get().slice().reverse()){ const it = map[m.f.Kodas]; if(it){ it.Atsakingas = m.eq.AtsakingasTekstas; it.Busena = m.eq.Busena; it.Komentarai = m.eq.Komentarai; if(m.eq.NurasymoPriezastis) it.NurasymoPriezastis = m.eq.NurasymoPriezastis; } }
    for(const [k,v] of Object.entries(kom.get())) if(map[k]) map[k].Pastabos = v;
    return Object.values(map);
  },
  moves(){ return [...store.get().map(m=>normMove(m.f, m.when, user)), ...demo.judejimai.map(f=>normMove(f))]; },
  async history(t){ return this.moves().filter(m=>m.Kodas===t).sort(byWhen); },
  async recent(){ return store.get().map(m=>normMove(m.f, m.when, user)).slice(0,10); },
  async comment(it, eq){ kom.set({...kom.get(), [it.Kodas]:eq.Pastabos}); },
  async add(f, m){ newStore.set([...newStore.get(), f]); store.set([{f:m, eq:{AtsakingasTekstas:f.Atsakingas, Busena:f.Busena, Komentarai:f.Komentarai}, when:new Date().toISOString()}, ...store.get()]); return 'n'+Date.now(); },
  async move(it, f, eq){ store.set([{f, eq:{...eq, AtsakingasTekstas:eq.AtsakingasTekstas, Busena:eq.Busena}, when:new Date().toISOString()}, ...store.get()]); }
};
const db = DEMO ? DM : SP;

/* ---------- Rodiniai ---------- */
function li(it){ const st = it.Busena && it.Busena!=='Naudojamas' ? ` <span class="st ${esc(it.Busena)}">${esc(it.Busena)}</span>` : '';
  return `<li class="it" data-t="${esc(it.Kodas)}"><div><div class="ty">${esc(typeOf(it))}${st}</div><div class="d">${esc(it.Aprasas)}</div><div class="s">${esc(it.Atsakingas||'—')}${it.Org?' · '+esc(it.Org):''}</div></div><div class="k">${esc(it.Kodas)}</div></li>`; }
function mv(m, withItem){
  return `<li data-t="${esc(m.Kodas)}"><div class="t">${esc(m.Veiksmas)}${withItem?' · '+esc(m.Kodas):''}</div>
  <div class="s">${m.IsKo||m.Kam?esc(m.IsKo)+' → '+esc(m.Kam||'—'):''}${m.Priezastis?' · '+esc(m.Priezastis):''}</div>
  <div class="s">${esc(fmt(m.when))} · ${esc(m.Atliko)}</div></li>`;
}
async function home(){
  if(fromPerz()) history.replaceState(null, '', location.pathname+location.search);
  show('home'); $('q').value=''; $('res').innerHTML='';
  const orgs=[...new Set(items.map(i=>i.Org).filter(Boolean))].sort(); $('org').hidden = orgs.length<2;
  if($('org').options.length!==orgs.length+1) $('org').innerHTML='<option value="">Visos organizacijos</option>'+orgs.map(o=>`<option>${esc(o)}</option>`).join('');
  const cnt={}; for(const i of items){ const t=typeOf(i); cnt[t]=(cnt[t]||0)+1; } const types=Object.keys(cnt).sort((a,b)=>cnt[b]-cnt[a]);
  if($('typ').options.length!==types.length+1) $('typ').innerHTML='<option value="">Visi tipai</option>'+types.map(t=>`<option value="${esc(t)}">${esc(t)} (${cnt[t]})</option>`).join('');
  $('org').value=''; $('typ').value=''; $('cnt').textContent='';
  try { const r = await db.recent(); $('recent').innerHTML = r.length ? r.map(m=>mv(m,true)).join('') : '<li class="note">Judėjimų dar nėra.</li>'; }
  catch(e){ $('recent').innerHTML = `<li class="err">${esc(e.message)}</li>`; }
}
function search(q){
  q = q.trim().toLowerCase(); const o = $('org').value, ty = $('typ').value; if(q.length<2 && !o && !ty){ $('res').innerHTML=''; $('cnt').textContent=''; return; }
  const all = items.filter(it=>(!o || it.Org===o) && (!ty || typeOf(it)===ty) && (q.length<2 || [it.Kodas,it.Turtas,it.InvNr,it.Aprasas,it.Atsakingas,it.SerijosNr,typeOf(it)].some(v=>String(v||'').toLowerCase().includes(q))))
    .sort((a,b)=>typeOf(a).localeCompare(typeOf(b),'lt') || String(a.Atsakingas).localeCompare(String(b.Atsakingas),'lt'));
  const r = all.slice(0,200);
  $('cnt').textContent = all.length ? `Rasta: ${all.length}${all.length>r.length?' (rodoma 200)':''}` : '';
  $('res').innerHTML = r.length ? r.map(li).join('') : '<li class="note">Nieko nerasta.</li>';
}
function find(code){
  code = String(code).trim();
  try { const u = new URL(code); code = u.searchParams.get('t') || u.hash.replace(/^#/,'') || code; } catch {}
  const digits = (code.match(/\d{10}/)||[])[0];
  const lc = code.toLowerCase();
  return items.find(it=>it.Kodas && it.Kodas.toLowerCase()===lc) || items.find(it=>it.Turtas===digits) || items.find(it=>String(it.InvNr).toLowerCase()===code.toLowerCase()) || items.find(it=>it.Turtas===code);
}
async function openItem(t){
  const it = items.find(x=>x.Kodas===t) || find(t);
  if(!it){ toast(`Įrenginys „${t}“ nerastas sąraše.`); return home(); }
  current = it; show('item');
  const off = it.Busena==='Laukia nurašymo' || it.Busena==='Nurašytas';
  $('v-item').innerHTML = `
    <p class="note">${esc(it.Kodas)}${it.Org?' · '+esc(it.Org):''}</p><h1 style="margin:4px 0 4px">${esc(typeOf(it))}</h1>
    <p style="font-size:18px;margin:0 0 14px">${esc(it.Aprasas)}</p>
    <div class="card"><span class="st ${esc(it.Busena)}">${esc(it.Busena)}</span>
      <dl>${[['Įrenginio nr.',it.Kodas],['Turto nr.',it.Turtas],['Atsakingas',it.Atsakingas||'—'],['Inventoriaus nr.',it.InvNr],['Serijos nr.',it.SerijosNr],['Tipas',[it.Tipas,it.TurtoRusis].filter(Boolean).join(', ')],['Vieta',it.Vieta],['Pirkimo data',String(it.KapData||'').slice(0,10)]].filter(([,v])=>v).map(([k,v])=>`<dt>${k}</dt><dd>${esc(v)}</dd>`).join('')}${it.NurasymoPriezastis?`<dt>Nurašymo priežastis</dt><dd>${esc(it.NurasymoPriezastis)}</dd>`:''}</dl>
      <label for="kom2">Komentaras</label><textarea id="kom2" rows="2">${esc(it.Pastabos||'')}</textarea>
      <p style="margin:8px 0 0"><button id="komsave" hidden>Išsaugoti komentarą</button></p></div>
    <div class="acts">
      <button class="pri" data-a="perduoti" ${off?'disabled':''}>Perduoti kitam</button>
      <button data-a="grazinti" ${off||it.Busena==='IT sandėlyje'?'disabled':''}>Grąžinti į IT</button>
      <button class="danger" data-a="nurasyti" ${off?'disabled':''}>Nurašyti</button>
    </div>
    <h2>Judėjimų istorija</h2><ul class="tl" id="hist"><li class="note">Kraunama…</li></ul>
    <p><button id="back">Atgal</button></p>`;
  $('back').onclick = () => fromPerz() ? window.PERZ.open() : home();
  $('kom2').oninput = () => { $('komsave').hidden = $('kom2').value.trim() === String(it.Pastabos||'').trim(); };
  $('komsave').onclick = async () => { const v = $('kom2').value.trim(); $('komsave').disabled = true;
    try { await db.comment(it, {Pastabos:v, Komentarai:withStatus(v, it.Busena)}); it.Pastabos = v; it.Komentarai = withStatus(v, it.Busena); $('komsave').hidden = true; toast('Komentaras išsaugotas.'); }
    catch(e){ toast('Nepavyko: '+e.message); } finally { $('komsave').disabled = false; } };
  for(const b of document.querySelectorAll('[data-a]')) b.onclick = () => startMove(b.dataset.a);
  try {
    const h = await db.history(it.Kodas);
    $('hist').innerHTML = h.length ? h.map(m=>`<li><b>${esc(m.Veiksmas)}</b>${m.IsKo||m.Kam?`: ${esc(m.IsKo)} → ${esc(m.Kam||'—')}`:''}${m.Priezastis?`<br>${esc(m.Priezastis)}`:''}<div class="d">${esc(fmt(m.when))} · ${esc(m.Atliko)}</div></li>`).join('') : '<li class="note">Judėjimų dar neužfiksuota.</li>';
  } catch(e){ $('hist').innerHTML = `<li class="err">${esc(e.message)}</li>`; }
}
function startMove(a){
  action = a; const A = ACT[a]; show('move');
  $('m-title').textContent = A.title;
  $('m-what').textContent = `${current.Kodas} · ${current.Aprasas} · dabar: ${current.Atsakingas}`;
  $('f-kam').hidden = a!=='perduoti'; $('f-why').hidden = a!=='nurasyti';
  $('kam').value=''; $('kom').value=''; $('m-err').textContent='';
  $('people').innerHTML = [...new Set(items.map(i=>i.Atsakingas).filter(Boolean))].sort((x,y)=>x.localeCompare(y,'lt')).map(p=>`<option value="${esc(p)}">`).join('');
}
async function saveMove(e){
  e.preventDefault(); const A = ACT[action], it = current;
  const kam = action==='perduoti' ? $('kam').value.trim() : action==='grazinti' ? C.itStorageName : '';
  if(action==='perduoti' && !kam){ $('m-err').textContent='Nurodykite, kam perduodama.'; return; }
  if(action==='perduoti' && kam===it.Atsakingas){ $('m-err').textContent='Įranga jau priskirta šiam darbuotojui.'; return; }
  if(action==='nurasyti' && $('why').value.startsWith('Kita') && !$('kom').value.trim()){ $('m-err').textContent='Įrašykite priežastį komentare.'; return; }
  const kom = $('kom').value.trim(), why = action==='nurasyti' ? $('why').value : '';
  const now = new Date().toISOString();
  const nr = 'J-'+now.replace(/\D/g,'').slice(0,14);
  const m = {Title:nr, Nr:nr, Kodas:it.Kodas, Turtas:it.Turtas||'', ...(it.Org?{Organizacija:it.Org}:{}), Aprasas:it.Aprasas||'', InvNr:it.InvNr||'', JudejimoTipas:A.type,
    AnkstesnisAtsakingasTekstas:it.Atsakingas||'', NaujasAtsakingasTekstas:kam, JudejimoData:now,
    Priezastis:[why,kom].filter(Boolean).join('. '), PranestaBuhalterijai:false};
  const resp = kam || it.Atsakingas || '';
  const eq = {AtsakingasTekstas:resp, Atsakingas:resp, Busena:A.status, Komentarai:withStatus(it.Komentarai, A.status), ...(action==='nurasyti'?{NurasymoPriezastis:m.Priezastis}:{})};
  $('msave').disabled = true;
  try {
    await db.move(it, m, eq);
    it.Atsakingas = resp; it.Busena = A.status; it.Komentarai = eq.Komentarai; it.Pastabos = stripStatus(eq.Komentarai); if(eq.NurasymoPriezastis) it.NurasymoPriezastis = eq.NurasymoPriezastis;
    toast('Išsaugota. Buhalterija gaus pranešimą.');
    openItem(it.Kodas);
  } catch(err){ $('m-err').textContent = 'Nepavyko išsaugoti: '+err.message; }
  finally { $('msave').disabled = false; }
}

/* ---------- Naujas įrenginys ---------- */
function nextCode(){ const n = Math.max(0, ...items.map(i=>+(/^IT-(\d+)$/.exec(i.Kodas)||[])[1]||0)); return 'IT-'+String(n+1).padStart(5,'0'); }
function openNew(code){
  show('new'); $('n-err').textContent='';
  for(const id of ['n-daiktas','n-atsak','n-turtas','n-kom','n-data']) $(id).value='';
  $('n-kodas').value = code || nextCode();
  const orgs = [...new Set(['Iremas','Letenerga','Projektų centras', ...items.map(i=>i.Org).filter(Boolean)])];
  $('n-org').innerHTML = orgs.map(o=>`<option>${esc(o)}</option>`).join('');
  $('people2').innerHTML = [...new Set(items.map(i=>i.Atsakingas).filter(Boolean))].sort((x,y)=>x.localeCompare(y,'lt')).map(p=>`<option value="${esc(p)}">`).join('');
}
async function saveNew(e){
  e.preventDefault();
  const kodas = $('n-kodas').value.trim().toUpperCase(), daiktas = $('n-daiktas').value.trim(), atsak = $('n-atsak').value.trim() || C.itStorageName;
  if(!/^IT-\d{5}$/.test(kodas)){ $('n-err').textContent='Įrenginio nr. turi būti formatu IT-00001.'; return; }
  if(items.some(i=>i.Kodas===kodas)){ $('n-err').textContent=`${kodas} jau užregistruotas.`; return; }
  if(!daiktas){ $('n-err').textContent='Įrašykite, koks tai daiktas.'; return; }
  const data = $('n-data').value, org = $('n-org').value, status = atsak===C.itStorageName ? 'IT sandėlyje' : 'Naudojamas';
  const kom = withStatus($('n-kom').value.trim(), status);
  const f = {Title:kodas, Kodas:kodas, Daiktas:daiktas, Aprasas:daiktas, Atsakingas:atsak, AtsakingasTekstas:atsak, Komentarai:kom, Busena:status,
    Turtas:$('n-turtas').value.trim(), Organizacija:org, ...(data?{PirkimoData:data+'T00:00:00Z', KapitalizacijosData:data+'T00:00:00Z'}:{})};
  const now = new Date().toISOString(), nr = 'J-'+now.replace(/\D/g,'').slice(0,14);
  const m = {Title:nr, Nr:nr, Kodas:kodas, Turtas:f.Turtas, Organizacija:org, Aprasas:daiktas, JudejimoTipas:'Kita', AnkstesnisAtsakingasTekstas:'',
    NaujasAtsakingasTekstas:atsak, JudejimoData:now, Priezastis:'Užregistruotas naujas įrenginys' /* NEKEISTI: pagal šį tekstą pranešimų srautas praleidžia įrašą */, PranestaBuhalterijai:false};
  $('nsave').disabled = true;
  try { await db.add(f, m); items = await db.all(); toast(`${kodas} užregistruotas.`); openItem(kodas); }
  catch(err){ $('n-err').textContent = 'Nepavyko išsaugoti: '+err.message; }
  finally { $('nsave').disabled = false; }
}

/* ---------- QR skenavimas ---------- */
let scanner;
async function startScan(){
  show('scan'); $('scanmsg').textContent='';
  try {
    scanner = new Html5Qrcode('reader');
    await scanner.start({facingMode:'environment'}, {fps:10, qrbox:{width:230,height:230}}, txt => { stopScan(); found(txt); });
  } catch(e){ scanner = null; $('scanmsg').textContent = 'Kamera nepasiekiama.'; }
}
async function stopScan(){ if(scanner){ try{ await scanner.stop(); scanner.clear(); }catch{} scanner=null; } }
function found(txt){ const it = find(txt); if(it) openItem(it.Kodas); else { toast(`Kodas „${txt}“ dar neregistruotas. Užregistruokite naują įrenginį.`); openNew(/^IT-\d+$/i.test(txt.trim()) ? txt.trim().toUpperCase() : ''); } }
async function scanPhoto(f){
  if(!f) return;
  try { const t = await new Html5Qrcode('reader-file').scanFile(f, false); await stopScan(); found(t); }
  catch { $('scanmsg').textContent = 'QR kodo nerasta.'; }
  $('photo').value='';
}

/* ---------- Nustatymai: trūkstamo „Judejimai“ sąrašo sukūrimas ---------- */
const X = v => String(v).replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const F = (name, disp, type, extra='') => `<Field Type="${type}" Name="${name}" StaticName="${name}" DisplayName="${X(disp)}" ${extra}/>`;
const CHX = (name, disp, ch) => `<Field Type="Choice" Name="${name}" StaticName="${name}" DisplayName="${X(disp)}" Format="Dropdown"><CHOICES>${ch.map(c=>`<CHOICE>${X(c)}</CHOICE>`).join('')}</CHOICES></Field>`;
const MV_FIELDS = [F('Kodas','Kodas','Text','Indexed="TRUE"'), F('Turtas','Turto nr.','Text'), F('Organizacija','Organizacija','Text'), F('Aprasas','Aprašas','Text'),
  CHX('JudejimoTipas','Judėjimo tipas',['Perdavimas','Nurašymas','Grąžinimas į sandėlį','Kita']),
  F('AnkstesnisAtsakingasTekstas','Ankstesnis atsakingas','Text'), F('NaujasAtsakingasTekstas','Naujas atsakingas','Text'),
  F('JudejimoData','Judėjimo data','DateTime','Format="DateTime"'), F('Priezastis','Priežastis','Note'),
  F('PranestaBuhalterijai','Pranešta buhalterijai','Boolean'), F('PranesimoLaikas','Pranešimo laikas','DateTime','Format="DateTime"')];
const alog = t => { $('a-log').textContent = t; };
async function makeLists(){
  if(DEMO){ alog('DEMO režime SharePoint nenaudojamas.'); return; }
  if(!listIds[C.equipmentList]) alog(`Įrangos sąrašo „${C.equipmentList}“ nėra: sukurkite jį SharePoint iš Excel.`);
  if(listIds[C.movementsList]){ alog(`Sąrašas „${C.movementsList}“ jau yra.`); return; }
  alog(`Kuriamas „${C.movementsList}“…`);
  const MG = {scopes:[`${SPROOT}/AllSites.Manage`]};
  const l = await sp('/lists', {...MG, method:'POST', body:JSON.stringify({Title:C.movementsList, BaseTemplate:100, AllowContentTypes:true, ContentTypesEnabled:false})});
  listIds[C.movementsList] = l.Id;
  for(const xml of MV_FIELDS) await sp(`/lists(guid'${l.Id}')/fields/createfieldasxml`, {...MG, method:'POST', body:JSON.stringify({parameters:{SchemaXml:xml, Options:8}})});
  try { await sp(`/lists(guid'${l.Id}')/fields/getbyinternalnameortitle('Title')`, {...MG, method:'POST', headers:{'X-HTTP-Method':'MERGE','IF-MATCH':'*'}, body:JSON.stringify({Title:'Nr', Required:false})}); } catch {}
  await SP.loadCols(C.movementsList);
  alog(`Sąrašas „${C.movementsList}“ sukurtas.`);
}

/* ---------- Paleidimas ---------- */
function route(){ if(location.hash==='#nustatymai'){ show('admin'); $('a-site').textContent = DEMO ? '(DEMO)' : C.siteHost+C.sitePath; } else if(location.hash==='#licencijos') window.LIC?.open(); else if(fromPerz()) window.PERZ?.open(); else if(!$('v-home').hidden || !$('v-admin').hidden || !$('v-lic').hidden || !$('v-perz').hidden) home(); }
async function ready(){
  $('who').textContent = user; $('logout').hidden = DEMO;
  try { await Promise.all([db.init(), loadTypes()]); items = await db.all(); }
  catch(e){ $('boot').hidden=false; $('boot').innerHTML = `<span class="err">Nepavyko pasiekti duomenų: ${esc(e.message)}</span>`; }
  window.LIC?.ready();
  const t = new URLSearchParams(location.search).get('t');
  if(location.hash==='#nustatymai' || location.hash==='#licencijos' || fromPerz()) route(); else if(t) openItem(t); else home();
}
$('home').onclick = home;
$('t-home').onclick = home;
$('t-perz').onclick = () => { if(fromPerz()) window.PERZ.open(); else location.hash = '#perziura'; };
$('scan').onclick = startScan;
$('addnew').onclick = () => openNew('');
$('nform').onsubmit = saveNew;
$('ncancel').onclick = home;
$('scanstop').onclick = async()=>{ await stopScan(); home(); };
$('photo').onchange = e => scanPhoto(e.target.files[0]);
$('q').oninput = e => search(e.target.value);
$('org').onchange = () => search($('q').value);
$('typ').onchange = () => search($('q').value);
$('q').onkeydown = e => { if(e.key==='Enter'){ const it=find(e.target.value); if(it) openItem(it.Kodas); } };
for(const id of ['res','recent']) $(id).onclick = e => { const l=e.target.closest('li[data-t]'); if(l) openItem(l.dataset.t); };
$('mform').onsubmit = saveMove;
$('mcancel').onclick = () => openItem(current.Kodas);
$('mklists').onclick = () => makeLists().catch(e=>alog('Klaida: '+e.message));
window.addEventListener('hashchange', route);
/* Licencijų skydeliui (licencijos.js) */
window.APP = {DEMO, sp, pages, show, esc, toast, SP, WEB, typeOf, openItem, items:()=>items};

if(DEMO){ $('demo').hidden=false; user='Demo vartotojas'; ready(); }
else {
  msalApp = new msal.PublicClientApplication({auth:{clientId:C.clientId, authority:'https://login.microsoftonline.com/'+C.tenantId, redirectUri:location.origin+location.pathname},
    cache:{cacheLocation:'localStorage'}});
  msalApp.initialize().then(()=>msalApp.handleRedirectPromise()).then(r=>{
    if(r) msalApp.setActiveAccount(r.account);
    const acc = msalApp.getActiveAccount() || msalApp.getAllAccounts()[0];
    if(!acc){ show('login'); return; }
    msalApp.setActiveAccount(acc); user = acc.name || acc.username; ready();
  }).catch(e=>{ $('boot').innerHTML = `<span class="err">Prisijungimo klaida: ${esc(e.message)}</span>`; });
  $('login').onclick = () => msalApp.loginRedirect({scopes:SCOPES, state:location.search});
  $('logout').onclick = () => msalApp.logoutRedirect();
}
}
