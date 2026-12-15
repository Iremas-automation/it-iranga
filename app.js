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
let items = [], current = null, action = null, user = '';

function toast(t){ const e=$('toast'); e.textContent=t; e.style.display='block'; clearTimeout(toast.h); toast.h=setTimeout(()=>e.style.display='none',3500); }
function show(v){ for(const s of document.querySelectorAll('main>section')) s.hidden = s.id !== 'v-'+v; $('boot').hidden = true; window.scrollTo(0,0); }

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

/* ---------- Duomenų sluoksnis: SharePoint per Microsoft Graph ---------- */
const GRAPH = 'https://graph.microsoft.com/v1.0';
const SCOPES = ['Sites.ReadWrite.All','User.Read'];
let msalApp, siteId, listIds = {}, cols = {};

async function token(scopes = SCOPES){
  const account = msalApp.getActiveAccount();
  try { return (await msalApp.acquireTokenSilent({scopes, account})).accessToken; }
  catch(e){ await msalApp.acquireTokenRedirect({scopes, account}); throw e; }
}
async function g(path, opt = {}, scopes){
  const url = path.startsWith('http') ? path : GRAPH + path;
  const r = await fetch(url, {...opt, headers:{Authorization:'Bearer '+await token(scopes), 'Content-Type':'application/json',
    Prefer:'HonorNonIndexedQueriesWarningMayFailRandomly', ...(opt.headers||{})}});
  if(!r.ok){ let m = r.status+''; try{ m += ' '+(await r.json()).error.message; }catch{} throw new Error(m); }
  return r.status === 204 ? null : r.json();
}
async function pages(path){ let out=[], next=path; while(next){ const r=await g(next); out=out.concat(r.value); next=r['@odata.nextLink']; } return out; }
const spMove = x => normMove(SP.read(C.movementsList, x.fields), x.createdDateTime, x.createdBy?.user?.displayName);

const SP = {
  async init(){
    siteId = (await g(`/sites/${C.siteHost}:${C.sitePath}`)).id;
    const ls = await g(`/sites/${siteId}/lists?$select=id,name,displayName`);
    for(const l of ls.value){ listIds[l.displayName] = l.id; listIds[l.name] = l.id; }
    for(const n of [C.equipmentList, C.movementsList]) if(listIds[n]){ try { const v = (await g(`/sites/${siteId}/lists/${listIds[n]}/columns?$select=name,displayName`)).value;
      cols[n] = {names:new Set(v.map(c=>c.name)), byDisp:new Map(v.map(c=>[c.displayName,c.name])), list:v}; } catch {} }
  },
  /* Sąrašai, sukurti „From Excel“, turi vidinius vardus field_1, field_2…: stulpelius atpažįstame ir pagal rodomą pavadinimą. */
  col(n, k){ const c = cols[n]; if(!c) return k; return c.names.has(k) ? k : c.byDisp.get(k); },
  read(n, f){ const c = cols[n]; if(!c) return f; const o = {...f}; for(const x of c.list) if(f[x.name]!==undefined && x.displayName!==x.name && o[x.displayName]===undefined) o[x.displayName] = f[x.name]; return o; },
  only(n, f){ const c = cols[n]; if(!c) return f; const has = k => !!this.col(n,k);
    return Object.fromEntries(Object.entries(f).filter(([k])=>has(k) && !(k==='Atsakingas' && has('AtsakingasTekstas')) && !(k==='Komentarai' && has('Busena'))).map(([k,v])=>[this.col(n,k),v])); },
  L(name){ const id = listIds[name]; if(!id) throw new Error(`Nerastas SharePoint sąrašas „${name}“. Atidarykite Nustatymus.`); return `/sites/${siteId}/lists/${id}/items`; },
  async all(){ return (await pages(this.L(C.equipmentList)+'?$expand=fields&$top=999')).map(x=>{ const f = this.read(C.equipmentList, x.fields); return normItem({...f, Kodas:f.Kodas || f.Title}, x.id); }); },
  async history(t){
    const r = await pages(this.L(C.movementsList)+`?$expand=fields&$filter=fields/${this.col(C.movementsList,'Kodas')||'Kodas'} eq '${t.replace(/'/g,"''")}'&$top=200`);
    return r.map(spMove).sort(byWhen);
  },
  async recent(){
    let r;
    try { r = (await g(this.L(C.movementsList)+'?$expand=fields&$orderby=createdDateTime desc&$top=10')).value; }
    catch { r = await pages(this.L(C.movementsList)+'?$expand=fields&$top=999'); }
    return r.map(spMove).sort(byWhen).slice(0,10);
  },
  async move(it, m, eq){
    await g(this.L(C.movementsList), {method:'POST', body:JSON.stringify({fields:this.only(C.movementsList, m)})});
    await g(this.L(C.equipmentList)+`/${it.id}/fields`, {method:'PATCH', body:JSON.stringify(this.only(C.equipmentList, eq))});
  },
  async add(f, m){
    const r = await g(this.L(C.equipmentList), {method:'POST', body:JSON.stringify({fields:this.only(C.equipmentList, f)})});
    await g(this.L(C.movementsList), {method:'POST', body:JSON.stringify({fields:this.only(C.movementsList, m)})});
    return r.id;
  }
};

/* ---------- DEMO: duomenys iš demo-data.json, nauji judėjimai tik šioje naršyklėje ---------- */
const store = { get(){ try{ return JSON.parse(localStorage.getItem('demoMoves2')||'[]'); }catch{ return []; } }, set(v){ try{ localStorage.setItem('demoMoves2', JSON.stringify(v)); }catch{} } };
let demo;
const newStore = { get(){ try{ return JSON.parse(localStorage.getItem('demoNew')||'[]'); }catch{ return []; } }, set(v){ try{ localStorage.setItem('demoNew', JSON.stringify(v)); }catch{} } };
const DM = {
  async init(){ const r = await fetch('demo-data.json'); if(!r.ok) throw new Error('programa dar nesukonfigūruota: įrašykite clientId ir tenantId faile config.js (žr. README)'); demo = await r.json(); },
  async all(){
    const map = Object.fromEntries([...demo.iranga, ...newStore.get()].map((x,i)=>[x.Kodas, normItem(x, String(i))]));
    for(const m of store.get().slice().reverse()){ const it = map[m.f.Kodas]; if(it){ it.Atsakingas = m.eq.AtsakingasTekstas; it.Busena = m.eq.Busena; it.Komentarai = m.eq.Komentarai; if(m.eq.NurasymoPriezastis) it.NurasymoPriezastis = m.eq.NurasymoPriezastis; } }
    return Object.values(map);
  },
  moves(){ return [...store.get().map(m=>normMove(m.f, m.when, user)), ...demo.judejimai.map(f=>normMove(f))]; },
  async history(t){ return this.moves().filter(m=>m.Kodas===t).sort(byWhen); },
  async recent(){ return store.get().map(m=>normMove(m.f, m.when, user)).slice(0,10); },
  async add(f, m){ newStore.set([...newStore.get(), f]); store.set([{f:m, eq:{AtsakingasTekstas:f.Atsakingas, Busena:f.Busena, Komentarai:f.Komentarai}, when:new Date().toISOString()}, ...store.get()]); return 'n'+Date.now(); },
  async move(it, f, eq){ store.set([{f, eq:{...eq, AtsakingasTekstas:eq.AtsakingasTekstas, Busena:eq.Busena}, when:new Date().toISOString()}, ...store.get()]); }
};
const db = DEMO ? DM : SP;

/* ---------- Rodiniai ---------- */
function li(it){ return `<li data-t="${esc(it.Kodas)}"><div class="t">${esc(it.Kodas)}${it.Org?' · '+esc(it.Org):''} · ${esc(it.Aprasas)}</div><div class="s">${esc(it.InvNr)} · ${esc(it.Atsakingas)} · ${esc(it.Busena)}</div></li>`; }
function mv(m, withItem){
  return `<li data-t="${esc(m.Kodas)}"><div class="t">${esc(m.Veiksmas)}${withItem?' · '+esc(m.Kodas):''}</div>
  <div class="s">${m.IsKo||m.Kam?esc(m.IsKo)+' → '+esc(m.Kam||'—'):''}${m.Priezastis?' · '+esc(m.Priezastis):''}</div>
  <div class="s">${esc(fmt(m.when))} · ${esc(m.Atliko)}</div></li>`;
}
async function home(){
  show('home'); $('q').value=''; $('res').innerHTML='';
  const orgs=[...new Set(items.map(i=>i.Org).filter(Boolean))].sort(); $('org').hidden = orgs.length<2;
  if($('org').options.length!==orgs.length+1) $('org').innerHTML='<option value="">Visos organizacijos</option>'+orgs.map(o=>`<option>${esc(o)}</option>`).join('');
  try { const r = await db.recent(); $('recent').innerHTML = r.length ? r.map(m=>mv(m,true)).join('') : '<li class="note">Judėjimų dar nėra.</li>'; }
  catch(e){ $('recent').innerHTML = `<li class="err">${esc(e.message)}</li>`; }
}
function search(q){
  q = q.trim().toLowerCase(); const o = $('org').value; if(q.length<2 && !o){ $('res').innerHTML=''; return; }
  const r = items.filter(it=>(!o || it.Org===o) && [it.Kodas,it.Turtas,it.InvNr,it.Aprasas,it.Atsakingas,it.SerijosNr].some(v=>String(v||'').toLowerCase().includes(q))).slice(0,30);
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
    <p class="note">Įrenginio nr.${it.Org?' · '+esc(it.Org):''}</p><div class="id">${esc(it.Kodas)}</div>
    <h1 style="font-size:24px;margin-top:10px">${esc(it.Aprasas)}</h1>
    <div class="card"><span class="st ${esc(it.Busena)}">${esc(it.Busena)}</span>
      <dl>${[['Turto nr.',it.Turtas],['Atsakingas',it.Atsakingas||'—'],['Inventoriaus nr.',it.InvNr],['Serijos nr.',it.SerijosNr],['Tipas',[it.Tipas,it.TurtoRusis].filter(Boolean).join(', ')],['Vieta',it.Vieta],['Pirkimo data',String(it.KapData||'').slice(0,10)]].filter(([,v])=>v).map(([k,v])=>`<dt>${k}</dt><dd>${esc(v)}</dd>`).join('')}${it.NurasymoPriezastis?`<dt>Nurašymo priežastis</dt><dd>${esc(it.NurasymoPriezastis)}</dd>`:''}${it.Pastabos?`<dt>Pastabos</dt><dd>${esc(it.Pastabos)}</dd>`:''}</dl></div>
    <div class="acts">
      <button class="pri" data-a="perduoti" ${off?'disabled':''}>Perduoti kitam</button>
      <button data-a="grazinti" ${off||it.Busena==='IT sandėlyje'?'disabled':''}>Grąžinti į IT</button>
      <button class="danger" data-a="nurasyti" ${off?'disabled':''}>Nurašyti</button>
    </div>
    <h2>Judėjimų istorija</h2><ul class="tl" id="hist"><li class="note">Kraunama…</li></ul>
    <p><button id="back">Atgal</button></p>`;
  $('back').onclick = home;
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
  show('scan'); $('scanmsg').textContent='Laikykite lipduką kameros rėmelyje.';
  try {
    scanner = new Html5Qrcode('reader');
    await scanner.start({facingMode:'environment'}, {fps:10, qrbox:{width:230,height:230}}, txt => { stopScan(); found(txt); });
  } catch(e){ scanner = null; $('scanmsg').textContent = 'Kamera nepasiekiama šioje naršyklėje. Spauskite „Nufotografuoti kodą“.'; }
}
async function stopScan(){ if(scanner){ try{ await scanner.stop(); scanner.clear(); }catch{} scanner=null; } }
function found(txt){ const it = find(txt); if(it) openItem(it.Kodas); else { toast(`Kodas „${txt}“ dar neregistruotas. Užregistruokite naują įrenginį.`); openNew(/^IT-\d+$/i.test(txt.trim()) ? txt.trim().toUpperCase() : ''); } }
async function scanPhoto(f){
  if(!f) return;
  try { const t = await new Html5Qrcode('reader-file').scanFile(f, false); await stopScan(); found(t); }
  catch { $('scanmsg').textContent = 'Nuotraukoje QR kodo neradau. Pabandykite iš arčiau ir ryškiau.'; }
  $('photo').value='';
}

/* ---------- Nustatymai: sąrašų sukūrimas ir importas ---------- */
const MANAGE = ['Sites.Manage.All'];
const T = (name, displayName, type, extra={}) => ({name, displayName, ...type, ...extra});
const CH = c => ({choice:{choices:c}});
const COLS = { // tas pats kaip /sharepoint/sukurti_sarasus.ps1
  eq: [T('Turtas','Turto nr. (apskaitos)',{text:{}},{indexed:true}), T('Organizacija','Organizacija',CH(['Iremas','Letenerga','Projektų centras'])), T('Aprasas','Aprašas',{text:{}}), T('TurtoKlase','Turto klasė',{text:{}}), T('KastuCentras','Kaštų centras',{text:{}}), T('DarbuotojoNr','Darbuotojo nr.',{text:{}}),
       T('Tipas','Tipas',CH(['Nešiojamas kompiuteris','Stacionarus kompiuteris','Kompiuteris','Monitorius','Doko stotelė','Mobilusis telefonas','Stacionarus telefonas','Planšetė','Spausdintuvas','Multifunkcinis įrenginys','Dokumentų naikiklis','Laminavimo aparatas','Radijo stotelė','Ausinės','UPS / maitinimas','Prieigos kontrolė','Tinklo įranga','Serveris / NAS','Vaizdo / garso įranga','Televizorius','Projektorius','Aplinkos stebėjimo įranga','Kita'])),
       T('TurtoRusis','Turto rūšis',CH(['Ilgalaikis turtas','Smulkus inventorius'])), T('InvNr','Inventoriaus nr.',{text:{}}), T('SerijosNr','Serijos nr.',{text:{}}),
       T('Atsakingas','Atsakingas',{personOrGroup:{}}), T('AtsakingasTekstas','Atsakingas (tekstu)',{text:{}}), T('Kiekis','Kiekis',{number:{}}),
       T('Busena','Būsena',CH(STATUS)), T('Vieta','Vieta',{text:{}}), T('KapitalizacijosData','Kapitalizacijos data',{dateTime:{format:'dateOnly'}}),
       T('NurasymoPriezastis','Nurašymo priežastis',{text:{}}), T('PaskutineInventorizacija','Paskutinė inventorizacija',{text:{}}), T('Pastabos','Pastabos',{text:{allowMultipleLines:true}})],
  mv: [T('Kodas','Kodas',{text:{}},{indexed:true}), T('Turtas','Turto nr.',{text:{}}), T('Organizacija','Organizacija',CH(['Iremas','Letenerga','Projektų centras'])), T('Aprasas','Aprašas',{text:{}}), T('InvNr','Inventoriaus nr.',{text:{}}),
       T('JudejimoTipas','Judėjimo tipas',CH(['Perdavimas','Nurašymas','Grąžinimas į sandėlį','Kita'])),
       T('AnkstesnisAtsakingas','Ankstesnis atsakingas',{personOrGroup:{}}), T('AnkstesnisAtsakingasTekstas','Ankstesnis atsakingas (tekstu)',{text:{}}),
       T('NaujasAtsakingas','Naujas atsakingas',{personOrGroup:{}}), T('NaujasAtsakingasTekstas','Naujas atsakingas (tekstu)',{text:{}}),
       T('JudejimoData','Judėjimo data',{dateTime:{}}), T('Priezastis','Priežastis',{text:{allowMultipleLines:true}}),
       T('PranestaBuhalterijai','Pranešta buhalterijai',{boolean:{}}), T('PranesimoLaikas','Pranešimo laikas',{dateTime:{}})]
};
const alog = t => { $('a-log').textContent = t; };
async function makeLists(){
  if(DEMO){ alog('DEMO režime SharePoint nenaudojamas.'); return; }
  for(const [name,cols] of [[C.equipmentList,COLS.eq],[C.movementsList,COLS.mv]]){
    if(listIds[name]){ alog(`Sąrašas „${name}“ jau yra.`); continue; }
    alog(`Kuriamas „${name}“…`);
    const l = await g(`/sites/${siteId}/lists`, {method:'POST', body:JSON.stringify({displayName:name, list:{template:'genericList'},
      columns: cols})}, MANAGE);
    listIds[name] = l.id;
    try { const cs = await g(`/sites/${siteId}/lists/${l.id}/columns`, {}, MANAGE); const ti = cs.value.find(c=>c.name==='Title');
      await g(`/sites/${siteId}/lists/${l.id}/columns/${ti.id}`, {method:'PATCH', body:JSON.stringify(name===C.equipmentList?{displayName:'Kodas', indexed:true, enforceUniqueValues:true}:{displayName:'Nr.'})}, MANAGE); } catch {}
  }
  alog('Sąrašai paruošti. Dabar importuokite įrangą.');
}
function parseCSV(s){
  s = s.replace(/^﻿/,''); const rows=[]; let row=[], f='', q=false;
  for(let i=0;i<s.length;i++){ const c=s[i];
    if(q){ if(c==='"'){ if(s[i+1]==='"'){ f+='"'; i++; } else q=false; } else f+=c; }
    else if(c==='"') q=true; else if(c===sep){ row.push(f); f=''; }
    else if(c==='\n'){ row.push(f.replace(/\r$/,'')); rows.push(row); row=[]; f=''; } else f+=c; }
  if(f||row.length){ row.push(f); rows.push(row); }
  const h = rows.shift(); return rows.filter(r=>r.length===h.length).map(r=>Object.fromEntries(h.map((k,i)=>[k,r[i]])));
}
async function importCSV(file){
  if(!file) return; if(DEMO){ alog('DEMO režime importas nevykdomas.'); return; }
  try {
    const rows = parseCSV(await file.text()); const have = new Set((await SP.all()).map(i=>i.Kodas));
    const tid = r => r['Title (Kodas)'] || r.Kodas;
    const todo = rows.filter(r=>tid(r) && !have.has(tid(r))); const path = SP.L(C.equipmentList).replace(/^\//,'');
    const V = v => v ? v : undefined;
    let done = 0;
    for(let i=0;i<todo.length;i+=20){
      const reqs = todo.slice(i,i+20).map((r,k)=>({id:String(k+1), method:'POST', url:'/'+path, headers:{'Content-Type':'application/json'},
        body:{fields:JSON.parse(JSON.stringify({Title:tid(r), Turtas:V(r.Turtas), Organizacija:V(r.Organizacija), TurtoKlase:V(r.TurtoKlase), KastuCentras:V(r.KastuCentras), DarbuotojoNr:V(r.DarbuotojoNr), Aprasas:V(r.Aprasas), Tipas:V(r.Tipas), TurtoRusis:V(r.TurtoRusis), InvNr:V(r.InvNr), SerijosNr:V(r.SerijosNr),
          AtsakingasTekstas:V(r.Atsakingas), Kiekis:Number(r.Kiekis)||1, Busena:r.Busena, NurasymoPriezastis:V(r.NurasymoPriezastis),
          PaskutineInventorizacija:V(r.PaskutineInventorizacija), Pastabos:V(r.Pastabos),
          KapitalizacijosData:r.KapitalizacijosData ? r.KapitalizacijosData+'T00:00:00Z' : undefined}))}}));
      const res = await g('/$batch', {method:'POST', body:JSON.stringify({requests:reqs})});
      const bad = res.responses.filter(x=>x.status>=300);
      if(bad.length) throw new Error(`${bad.length} įrašų nepavyko (pvz. ${bad[0].status} ${bad[0].body?.error?.message||''})`);
      done += reqs.length; alog(`Importuota ${done} iš ${todo.length}…`);
    }
    alog(`Baigta: importuota ${done}, praleista (jau buvo) ${rows.length-todo.length}.`);
    items = await db.all();
  } catch(e){ alog('Klaida: '+e.message); }
}

/* ---------- Paleidimas ---------- */
function route(){ if(location.hash==='#nustatymai'){ show('admin'); $('a-site').textContent = DEMO ? '(DEMO)' : C.siteHost+C.sitePath; } else if(location.hash==='#licencijos') window.LIC?.open(); else if(!$('v-home').hidden || !$('v-admin').hidden || !$('v-lic').hidden) home(); }
async function ready(){
  $('who').textContent = user; $('logout').hidden = DEMO;
  try { await db.init(); items = await db.all(); }
  catch(e){ $('boot').hidden=false; $('boot').innerHTML = `<span class="err">Nepavyko pasiekti duomenų: ${esc(e.message)}</span> <a href="#nustatymai">Nustatymai</a>`; }
  window.LIC?.ready();
  const t = new URLSearchParams(location.search).get('t');
  if(location.hash==='#nustatymai' || location.hash==='#licencijos') route(); else if(t) openItem(t); else home();
}
$('home').onclick = home;
$('scan').onclick = startScan;
$('addnew').onclick = () => openNew('');
$('nform').onsubmit = saveNew;
$('ncancel').onclick = home;
$('scanstop').onclick = async()=>{ await stopScan(); home(); };
$('photo').onchange = e => scanPhoto(e.target.files[0]);
$('q').oninput = e => search(e.target.value);
$('org').onchange = () => search($('q').value);
$('q').onkeydown = e => { if(e.key==='Enter'){ const it=find(e.target.value); if(it) openItem(it.Kodas); } };
for(const id of ['res','recent']) $(id).onclick = e => { const l=e.target.closest('li[data-t]'); if(l) openItem(l.dataset.t); };
$('mform').onsubmit = saveMove;
$('mcancel').onclick = () => openItem(current.Kodas);
$('mklists').onclick = () => makeLists().catch(e=>alog('Klaida: '+e.message));
$('csv').onchange = e => importCSV(e.target.files[0]);
window.addEventListener('hashchange', route);
/* Licencijų skydeliui (licencijos.js) */
window.APP = {DEMO, g, pages, show, esc, toast, SP, get siteId(){ return siteId; }};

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
