/* Licencijų ir sertifikatų galiojimo skydelis (#licencijos).
   SharePoint sąrašas: config.licensesList (numatyta „Licencijos“). DEMO režime duomenys iš licencijos-demo.json,
   pakeitimai saugomi tik šioje naršyklėje. Priklauso nuo window.APP, kurį eksportuoja app.js. */
{
const A = window.APP, C = window.APP_CONFIG || {}, $ = id => document.getElementById(id), esc = A.esc;
const LIST = C.licensesList || 'Licencijos';
const TIPAI = ['Programinė licencija','Prenumerata','SSL sertifikatas','Kitas sertifikatas','Domenas','Palaikymo sutartis','Garantija','Kita'];
const ORGS = ['Iremas','Letenerga','Projektų centras'];
const PERIODAI = ['Metinė','Mėnesinė','Vienkartinė','Kita'];
const BUSENOS = ['Aktyvi','Nebenaudojama'];
const DAY = 86400000;
const FIELDS = ['Title','Tipas','Organizacija','Tiekejas','Kiekis','PriskirtaKam','IsigijimoData','GaliojaIki','AutoPratesimas','Kaina','MokejimoPeriodas','AtsakingasTekstas','PriminimasDienomis','Nuoroda','Pastabos','Busena'];

/* SharePoint stulpeliai (tas pats kaip /licencijos/sukurti_sarasa.ps1), CAML XML SharePoint REST API */
const X = v => String(v).replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]));
const F = (name, disp, type, extra='') => `<Field Type="${type}" Name="${name}" StaticName="${name}" DisplayName="${X(disp)}" ${extra}/>`;
const CHX = (name, disp, ch) => `<Field Type="Choice" Name="${name}" StaticName="${name}" DisplayName="${X(disp)}" Format="Dropdown"><CHOICES>${ch.map(c=>`<CHOICE>${X(c)}</CHOICE>`).join('')}</CHOICES></Field>`;
const COLS = [CHX('Tipas','Tipas',TIPAI), CHX('Organizacija','Organizacija',ORGS), F('Tiekejas','Tiekėjas','Text'),
  F('Kiekis','Kiekis (vietų)','Number'), F('PriskirtaKam','Kam priskirta','Text'),
  F('IsigijimoData','Įsigijimo data','DateTime','Format="DateOnly"'), F('GaliojaIki','Galioja iki','DateTime','Format="DateOnly" Indexed="TRUE"'),
  F('AutoPratesimas','Pratęsiama automatiškai','Boolean'), F('Kaina','Kaina, EUR','Number'), CHX('MokejimoPeriodas','Mokėjimo periodas',PERIODAI),
  F('AtsakingasTekstas','Atsakingas','Text'), F('PriminimasDienomis','Priminti prieš (d.)','Number'), CHX('Busena','Būsena',BUSENOS),
  F('Nuoroda','Nuoroda (tiekėjo portalas)','Text'), F('Pastabos','Pastabos','Note')];

let lics = [], cur = null, filt = '', noDemo = false;

/* ---------- Duomenys ---------- */
const store = { get(){ try{ return JSON.parse(localStorage.getItem('demoLic1')||'{}'); }catch{ return {}; } }, set(v){ try{ localStorage.setItem('demoLic1', JSON.stringify(v)); }catch{} } };
const day = s => s ? String(s).slice(0,10) : '';
const norm = (f, id) => ({id, ...Object.fromEntries(FIELDS.map(k=>[k, f[k] ?? ''])), IsigijimoData:day(f.IsigijimoData), GaliojaIki:day(f.GaliojaIki),
  Kiekis:f.Kiekis===''||f.Kiekis==null?'':Number(f.Kiekis), PriminimasDienomis:Number(f.PriminimasDienomis)||30, AutoPratesimas:!!f.AutoPratesimas, Busena:f.Busena||'Aktyvi'});
const DB = A.DEMO ? {
  async all(){
    let base = [];
    try { const r = await fetch('licencijos-demo.json'); if(r.ok) base = (await r.json()).licencijos || []; } catch {}
    if(!base.length) noDemo = true;
    const ed = store.get(), map = new Map(base.map(x=>[x.id, x]));
    for(const [id,f] of Object.entries(ed)) f ? map.set(id, {...map.get(id), ...f, id}) : map.delete(id);
    return [...map.values()].map(x=>norm(x, x.id));
  },
  async save(id, f){ const ed = store.get(); id = id || 'N'+Date.now(); ed[id] = f; store.set(ed); return id; }
} : {
  L(){ return A.SP.L(LIST); },
  async all(){
    await A.SP.loadCols(LIST).catch(()=>{});
    return (await A.pages(this.L()+'?$top=5000')).map(x=>norm(A.SP.read(LIST, x), String(x.Id)));
  },
  async save(id, f){
    const body = A.SP.only(LIST, {...f, IsigijimoData:f.IsigijimoData?f.IsigijimoData+'T00:00:00Z':null, GaliojaIki:f.GaliojaIki?f.GaliojaIki+'T00:00:00Z':null,
      Kiekis:f.Kiekis===''?null:Number(f.Kiekis), Kaina:f.Kaina===''?null:Number(f.Kaina)});
    if(id){ await A.sp(this.L()+`(${id})`, {method:'POST', headers:{'X-HTTP-Method':'MERGE','IF-MATCH':'*'}, body:JSON.stringify(body)}); return id; }
    return String((await A.sp(this.L(), {method:'POST', body:JSON.stringify(body)})).Id);
  }
};

/* ---------- Galiojimo būsena ---------- */
function today(){ const d = new Date(); return Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()); }
function left(l){ if(!l.GaliojaIki) return null; const [y,m,d] = l.GaliojaIki.split('-').map(Number); return Math.round((Date.UTC(y,m-1,d)-today())/DAY); }
function kat(l){
  if(l.Busena==='Nebenaudojama') return 'off';
  const n = left(l); if(n===null) return 'nt';
  return n < 0 ? 'exp' : n <= l.PriminimasDienomis ? 'soon' : n <= 90 ? 'near' : 'ok';
}
const KAT = {exp:'Pasibaigę', soon:'Laikas pratęsti', near:'Per 90 dienų', ok:'Galioja', nt:'Neterminuotos', off:'Nebenaudojamos'};
function badge(l){
  const n = left(l), k = kat(l);
  const t = k==='off' ? 'nebenaudojama' : n===null ? 'neterminuota' : n<0 ? `pasibaigė prieš ${-n} d.` : n===0 ? 'baigiasi šiandien' : `liko ${n} d.`;
  return `<span class="lb ${k}">${t}</span>`;
}
const dfmt = s => s ? new Date(s+'T00:00:00').toLocaleDateString('lt-LT') : '—';

/* ---------- Skydelis ---------- */
function summary(){
  const c = count(); const el = $('lic-link'); if(!el) return;
  if(!lics.length){ el.innerHTML = `<b>Licencijos ir sertifikatai</b><span class="note">${noDemo?'testiniai duomenys neįkelti':'įrašų dar nėra'}</span>`; return; }
  el.innerHTML = `<b>Licencijos ir sertifikatai</b><span>${c.exp?`<span class="lb exp">${c.exp} pasibaigę</span> `:''}${c.soon?`<span class="lb soon">${c.soon} laikas pratęsti</span> `:''}${!c.exp&&!c.soon?'viskas galioja':''}</span>`;
}
function count(){ const c = {}; for(const l of lics){ const k = kat(l); c[k] = (c[k]||0)+1; } return c; }
function board(){
  A.show('lic'); const c = count();
  const orgs = [...new Set(lics.map(l=>l.Organizacija).filter(Boolean))].sort();
  $('v-lic').innerHTML = `
    <h1>Licencijos ir sertifikatai</h1>
    <div class="ltiles">${['exp','soon','near','ok'].map(k=>`<button class="lt ${k}${filt===k?' on':''}" data-k="${k}" aria-pressed="${filt===k}"><b>${c[k]||0}</b>${KAT[k]}</button>`).join('')}</div>
    <p class="note">„Laikas pratęsti“: iki galiojimo pabaigos liko mažiau nei nurodyta lauke „Priminti prieš“ (numatyta 30 d.).</p>
    <div class="row" style="margin-top:12px">
      <input id="lq" type="search" placeholder="Ieškoti: pavadinimas, tiekėjas, kam priskirta" autocomplete="off">
      <select id="lt" aria-label="Tipas"><option value="">Visi tipai</option>${TIPAI.map(t=>`<option>${t}</option>`).join('')}</select>
      ${orgs.length>1?`<select id="lo" aria-label="Organizacija"><option value="">Visos organizacijos</option>${orgs.map(o=>`<option>${esc(o)}</option>`).join('')}</select>`:''}
    </div>
    <label style="font-weight:600;display:flex;gap:8px;align-items:center"><input type="checkbox" id="loff" style="width:auto;min-height:0"> Rodyti nebenaudojamas</label>
    ${noDemo&&!lics.length?'<p class="note">DEMO režimas: testinių duomenų failas licencijos-demo.json šioje svetainėje neįkeltas. Galite pridėti įrašų patys (jie liks tik šioje naršyklėje).</p>':''}
    <ul class="list" id="lres"></ul>
    <div class="row"><button class="pri" id="lnew">Pridėti naują</button><button id="lback">Atgal</button></div>`;
  for(const b of document.querySelectorAll('.lt')) b.onclick = () => { filt = filt===b.dataset.k ? '' : b.dataset.k; board(); };
  for(const id of ['lq','lt','lo','loff']) if($(id)) $(id).oninput = render;
  $('lres').onclick = e => { const x = e.target.closest('li[data-id]'); if(x) edit(x.dataset.id); };
  $('lnew').onclick = () => edit(null);
  $('lback').onclick = () => { location.hash = ''; };
  render();
}
function render(){
  const q = ($('lq').value||'').toLowerCase(), t = $('lt').value, o = $('lo')?.value || '', off = $('loff').checked;
  const r = lics.filter(l => (!filt || kat(l)===filt) && (off || filt || kat(l)!=='off') && (!t || l.Tipas===t) && (!o || l.Organizacija===o) &&
      (!q || [l.Title,l.Tiekejas,l.PriskirtaKam,l.AtsakingasTekstas,l.Pastabos].some(v=>String(v||'').toLowerCase().includes(q))))
    .sort((a,b)=>(a.GaliojaIki||'9999').localeCompare(b.GaliojaIki||'9999'));
  $('lres').innerHTML = r.length ? r.map(l=>`<li data-id="${esc(l.id)}" class="lrow">
      <div><div class="t">${esc(l.Title)}</div><div class="s">${esc(l.Tipas)}${l.Organizacija?' · '+esc(l.Organizacija):''}${l.Tiekejas?' · '+esc(l.Tiekejas):''}${l.Kiekis!==''&&l.Kiekis>1?' · '+l.Kiekis+' vietų':''}${l.AutoPratesimas?' · auto pratęsimas':''}</div></div>
      <div class="lr"><div>${dfmt(l.GaliojaIki)}</div>${badge(l)}</div></li>`).join('') : '<li class="note">Nieko nerasta.</li>';
}

/* ---------- Kortelė / redagavimas ---------- */
const opt = (arr, v) => arr.map(x=>`<option${x===v?' selected':''}>${esc(x)}</option>`).join('');
function edit(id){
  cur = id ? lics.find(l=>l.id===id) : norm({Tipas:'Programinė licencija', MokejimoPeriodas:'Metinė', Organizacija:'Iremas'}, null);
  if(!cur) return board();
  const l = cur; A.show('lic');
  $('v-lic').innerHTML = `
    <p class="note">${id?'Licencija / sertifikatas':'Naujas įrašas'}</p>
    <h1 style="font-size:26px">${id?esc(l.Title):'Pridėti licenciją ar sertifikatą'}</h1>
    ${id?`<div class="card"><b>Galioja iki ${dfmt(l.GaliojaIki)}</b> ${badge(l)}${l.Nuoroda?`<p style="margin:8px 0 0"><a href="${esc(l.Nuoroda)}" target="_blank" rel="noopener">Atidaryti tiekėjo portalą</a></p>`:''}</div>`:''}
    <form id="lform">
      <label for="f-Title">Pavadinimas</label><input id="f-Title" required value="${esc(l.Title)}" placeholder="pvz. Microsoft 365 Business Premium, SSL *.imone.lt">
      <div class="row"><div><label for="f-Tipas">Tipas</label><select id="f-Tipas">${opt(TIPAI,l.Tipas)}</select></div>
        <div><label for="f-Organizacija">Organizacija</label><select id="f-Organizacija">${opt(ORGS,l.Organizacija)}</select></div></div>
      <div class="row"><div><label for="f-GaliojaIki">Galioja iki</label><input id="f-GaliojaIki" type="date" value="${esc(l.GaliojaIki)}"></div>
        <div><label for="f-PriminimasDienomis">Priminti prieš (d.)</label><input id="f-PriminimasDienomis" type="number" min="0" value="${esc(l.PriminimasDienomis)}"></div></div>
      ${id&&l.GaliojaIki?`<p class="row"><button type="button" id="lext1">Pratęsta 1 metams</button><button type="button" id="lext2">Pratęsta 1 mėn.</button></p>`:''}
      <div class="row"><div><label for="f-Tiekejas">Tiekėjas</label><input id="f-Tiekejas" value="${esc(l.Tiekejas)}"></div>
        <div><label for="f-Kiekis">Kiekis (vietų)</label><input id="f-Kiekis" type="number" min="0" value="${esc(l.Kiekis)}"></div></div>
      <label for="f-PriskirtaKam">Kam priskirta (darbuotojai, įrenginys, serveris, svetainė)</label><input id="f-PriskirtaKam" value="${esc(l.PriskirtaKam)}">
      <div class="row"><div><label for="f-AtsakingasTekstas">Atsakingas už pratęsimą</label><input id="f-AtsakingasTekstas" value="${esc(l.AtsakingasTekstas)}"></div>
        <div><label for="f-IsigijimoData">Įsigijimo data</label><input id="f-IsigijimoData" type="date" value="${esc(l.IsigijimoData)}"></div></div>
      <div class="row"><div><label for="f-Kaina">Kaina, EUR</label><input id="f-Kaina" type="number" min="0" step="0.01" value="${esc(l.Kaina)}"></div>
        <div><label for="f-MokejimoPeriodas">Mokėjimo periodas</label><select id="f-MokejimoPeriodas">${opt(PERIODAI,l.MokejimoPeriodas)}</select></div></div>
      <label style="display:flex;gap:8px;align-items:center"><input type="checkbox" id="f-AutoPratesimas" style="width:auto;min-height:0"${l.AutoPratesimas?' checked':''}> Pratęsiama automatiškai</label>
      <label for="f-Nuoroda">Nuoroda į tiekėjo portalą</label><input id="f-Nuoroda" type="url" value="${esc(l.Nuoroda)}" placeholder="https://">
      <label for="f-Pastabos">Pastabos</label><textarea id="f-Pastabos" rows="3" placeholder="Licencijos raktų čia nerašykite">${esc(l.Pastabos)}</textarea>
      <label for="f-Busena">Būsena</label><select id="f-Busena">${opt(BUSENOS,l.Busena)}</select>
      <p id="l-err" class="err"></p>
      <div class="row"><button type="submit" class="pri" id="lsave">Išsaugoti</button><button type="button" id="lcancel">Atšaukti</button></div>
    </form>`;
  $('lcancel').onclick = board;
  const ext = (y,m) => { const v = $('f-GaliojaIki').value; if(!v) return; const d = new Date(v+'T00:00:00Z'); d.setUTCFullYear(d.getUTCFullYear()+y, d.getUTCMonth()+m); $('f-GaliojaIki').value = d.toISOString().slice(0,10); A.toast('Nauja data įrašyta formoje. Spauskite „Išsaugoti“.'); };
  if($('lext1')){ $('lext1').onclick = () => ext(1,0); $('lext2').onclick = () => ext(0,1); }
  $('lform').onsubmit = save;
}
async function save(e){
  e.preventDefault();
  const f = Object.fromEntries(FIELDS.map(k=>{ const el = $('f-'+k); return [k, el.type==='checkbox' ? el.checked : el.value.trim()]; }));
  f.PriminimasDienomis = Number(f.PriminimasDienomis)||30;
  if(!f.Title){ $('l-err').textContent = 'Įrašykite pavadinimą.'; return; }
  if(!f.GaliojaIki && !confirmNoDate()) return;
  $('lsave').disabled = true;
  try {
    const id = await DB.save(cur.id, f);
    const n = norm(f, id); const i = lics.findIndex(l=>l.id===id); if(i>=0) lics[i] = n; else lics.push(n);
    A.toast(A.DEMO ? 'Išsaugota (DEMO: tik šioje naršyklėje).' : 'Išsaugota.'); summary(); board();
  } catch(err){ $('l-err').textContent = 'Nepavyko išsaugoti: '+err.message; $('lsave').disabled = false; }
}
function confirmNoDate(){ if(cur._noDateOk) return true; cur._noDateOk = true; $('l-err').textContent = 'Nenurodyta galiojimo data. Jei licencija neterminuota, spauskite „Išsaugoti“ dar kartą.'; return false; }

/* ---------- Nustatymai: sąrašo sukūrimas ---------- */
async function makeList(log){
  if(A.DEMO){ log('DEMO režime SharePoint nenaudojamas.'); return; }
  const ls = await A.sp(`/lists?$select=Id,Title&$filter=Hidden eq false`);
  if(ls.value.some(l=>l.Title===LIST)){ log(`Sąrašas „${LIST}“ jau yra.`); return; }
  log(`Kuriamas „${LIST}“…`);
  const MG = {scopes:[`https://${C.siteHost}/AllSites.Manage`]};
  const l = await A.sp('/lists', {...MG, method:'POST', body:JSON.stringify({Title:LIST, BaseTemplate:100, AllowContentTypes:true, ContentTypesEnabled:false})});
  for(const xml of COLS) await A.sp(`/lists(guid'${l.Id}')/fields/createfieldasxml`, {...MG, method:'POST', body:JSON.stringify({parameters:{SchemaXml:xml, Options:8}})});
  try { await A.sp(`/lists(guid'${l.Id}')/fields/getbyinternalnameortitle('Title')`, {...MG, method:'POST', headers:{'X-HTTP-Method':'MERGE','IF-MATCH':'*'}, body:JSON.stringify({Title:'Pavadinimas'})}); } catch {}
  await A.SP.init(); await A.SP.loadCols(LIST);
  loaded = null; lics = []; summary();
  log(`Sąrašas „${LIST}“ sukurtas.`);
}
function adminUI(){
  const s = $('v-admin'); if(!s || $('mklic')) return;
  const back = s.querySelector('p:last-child');
  const h = document.createElement('div');
  h.innerHTML = `<h2>3. Licencijų ir sertifikatų sąrašas</h2><p class="note">Sukuria sąrašą „${esc(LIST)}“ galiojimo skydeliui.</p><button id="mklic">Sukurti sąrašą</button><p id="lic-log" class="note"></p>`;
  s.insertBefore(h, back);
  const log = t => { $('lic-log').textContent = t; };
  $('mklic').onclick = () => makeList(log).catch(e=>log('Klaida: '+e.message));
}

/* ---------- Stilius ir paleidimas ---------- */
const css = document.createElement('style');
css.textContent = `
:root{--warn:light-dark(#8a5a00,#ffc46b);--warnbg:light-dark(#fff4d6,#3a2c0a);--redbg:light-dark(#fde8e6,#3b1714);--okbg:light-dark(#e6f4ea,#13301e)}
.lb{display:inline-block;font-size:13px;font-weight:700;padding:2px 8px;border-radius:999px;white-space:nowrap;background:var(--card);color:var(--mut)}
.lb.exp{background:var(--redbg);color:var(--red)}.lb.soon{background:var(--warnbg);color:var(--warn)}.lb.near{background:var(--card);color:var(--ink)}.lb.ok{background:var(--okbg);color:var(--ok)}
.ltiles{display:grid;grid-template-columns:repeat(auto-fit,minmax(140px,1fr));gap:10px}
.lt{min-height:96px;display:flex;flex-direction:column;align-items:flex-start;justify-content:center;text-align:left;font-weight:600;font-size:14px}
.lt b{font-size:36px;line-height:1;font-weight:800}
.lt.exp b{color:var(--red)}.lt.soon b{color:var(--warn)}.lt.ok b{color:var(--ok)}
.lt.on{outline:3px solid var(--y);outline-offset:-1px}
.lrow{display:flex;gap:12px;align-items:center;justify-content:space-between}.lrow>div:first-child{flex:1}
.lr{text-align:right;font-weight:700;font-size:14px;display:flex;flex-direction:column;align-items:flex-end;gap:4px}
#lic-link{display:flex;flex-wrap:wrap;gap:8px 12px;align-items:center;justify-content:space-between;text-decoration:none;color:inherit;margin-top:16px}
`;
document.head.appendChild(css);

let loaded = null;
async function load(){
  try { lics = await DB.all(); }
  catch(e){ lics = []; const el = $('lic-link'); if(el) el.innerHTML = `<b>Licencijos ir sertifikatai</b><span class="note">${esc(String(e.message).includes('nėra sąrašo')?'sąrašas dar nesukurtas (Nustatymai)':e.message)}</span>`; throw e; }
  summary();
}
window.LIC = {
  async open(){
    if(!loaded) loaded = load().catch(e=>e);
    const r = await loaded; if(r instanceof Error){ A.show('lic'); $('v-lic').innerHTML = `<h1>Licencijos ir sertifikatai</h1><p class="err">${esc(r.message)}</p><p><a href="#nustatymai">Nustatymai</a> · <a href="#">Atgal</a></p>`; loaded = null; return; }
    board();
  },
  ready(){ adminUI(); if(!loaded) loaded = load().catch(e=>e); }
};
}
