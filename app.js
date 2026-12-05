/* Despesas & Km — app Android ligada ao OneDrive/Outlook da empresa */
const Cap = MS.Cap;
const NATIVE = MS.native;
const Camera = NATIVE ? MS.reg('Camera') : null;
const FS = NATIVE ? MS.reg('Filesystem') : null;
const IOS = NATIVE && Cap.getPlatform && Cap.getPlatform()==='ios';
const TR = NATIVE ? MS.reg(IOS ? 'VisionOCR' : 'TextRecognition') : null;  // iPhone: Apple Vision; Android: ML Kit
const AppP = NATIVE ? MS.reg('App') : null;
const Share = NATIVE ? MS.reg('Share') : null;
const DocScan = NATIVE ? MS.reg('DocumentScanner') : null;

const CATS = [
  ['comidas','Comidas','Comida'],['gasoil','Gasoil','Gasoil'],['hotel','Hotel','Hotel'],
  ['peaje','Portagens (Peaje)','Peaje'],['parking','Parking','Parking'],
  ['transporte','Comboio / Avião / Táxi','Taxi'],['invitaciones','Convites clientes','Invitación cliente'],
  ['mantenimiento','Manutenção veículo','Mantenimiento'],['correo','Correio / Fax','Correo'],['varios','Vários','Varios']
];
const CAT = Object.fromEntries(CATS.map(c => [c[0], {nome:c[1], desc:c[2]}]));
const MESES_PT = I18N.meses;
const $ = id => document.getElementById(id);
const eur = n => (Number(n)||0).toLocaleString(I18N.locale,{minimumFractionDigits:2,maximumFractionDigits:2}) + ' €';
const pad = n => String(n).padStart(2,'0');
const isoDay = d => `${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}`;
const fmtD = iso => iso ? iso.slice(8,10)+'/'+iso.slice(5,7) : '';
const parseNum = v => { const n = parseFloat(String(v).replace(/\s|€/g,'').replace(',','.')); return isNaN(n) ? null : n; };
const addMonth = (mes, k) => { let [y,m] = mes.split('-').map(Number); m += k; while(m<1){m+=12;y--} while(m>12){m-=12;y++} return `${y}-${pad(m)}`; };
const mesLabel = mes => { const [y,m] = mes.split('-').map(Number); return MESES_PT[m-1]+' '+y; };
const b64 = s => Uint8Array.from(atob(s), c => c.charCodeAt(0));
const u8ToB64 = u8 => { let s=''; for(let i=0;i<u8.length;i+=0x8000) s+=String.fromCharCode.apply(null,u8.subarray(i,i+0x8000)); return btoa(s); };
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2,8);
const addDays=(iso,n)=>{const d=new Date(iso+'T12:00');d.setDate(d.getDate()+n);return isoDay(d)};

/* ================= Dados + sincronização ================= */
const VAZIO = () => ({ v:1, cfg:{}, gastos:{}, kms:{} });
const D = { dados: VAZIO(), fila: [], pasta: null, teste: false, sync: 'ok', erro: null, pendUri: {}, webBlobs: {} };
const full = p => `${D.pasta}/${p}`;
const dataPath = () => `${D.pasta}/App Despesas/dados.json`;
const fotoPath = (mes, id, ext) => `App Despesas/Talões/${mes}/${id}.${ext}`; // relativo à pasta

function applyOp(d, o) {
  if (o.t === 'gasto') d.gastos[o.g.id] = o.g;
  else if (o.t === 'del') delete d.gastos[o.id];
  else if (o.t === 'km') d.kms[o.mes] = { semanas: o.semanas };
  else if (o.t === 'cfg') d.cfg = o.cfg;
  else if (o.t === 'envios') d.envios = o.envios;
}
async function saveLocal() { await MS.store.set('dados', D.dados); await MS.store.set('fila', D.fila); }
async function op(o) { D.fila.push(o); applyOp(D.dados, o); await saveLocal(); render(); sync(); }

let syncing = null;
function sync() { if (!syncing) syncing = doSync().finally(() => { syncing = null; if (D.fila.length && D.sync==='ok') sync(); }); return syncing; }
async function doSync() {
  if (D.teste) { setSync('teste'); return; }
  if (!D.pasta) return;
  setSync('a');
  try {
    // 1) fotos pendentes e fotos apagadas
    for (const o of D.fila) {
      if (o.t === 'gasto' && o.pend) {
        const bytes = await lerPend(o.pend);
        await MS.drive.put(full(o.g.foto), bytes, o.g.tipo === 'pdf' ? 'application/pdf' : 'image/jpeg');
        await apagarPend(o.pend); delete D.pendUri[o.g.id]; o.pend = null; await saveLocal();
      }
      if (o.t === 'del' && o.foto && !o.fotoApagada) { await MS.drive.del(full(o.foto)); o.fotoApagada = true; await saveLocal(); }
    }
    // 2) dados: ler a versão do OneDrive, aplicar alterações, gravar (repete se outro telemóvel gravou entretanto)
    for (let tent = 0; tent < 4; tent++) {
      const r = await MS.drive.getJson(dataPath());
      const dados = r ? Object.assign(VAZIO(), r.data) : VAZIO();
      const n = D.fila.length;
      if (!n) { D.dados = dados; await saveLocal(); break; }
      D.fila.slice(0, n).forEach(o => applyOp(dados, o));
      const w = await MS.drive.putJson(dataPath(), dados, r ? r.etag : null);
      if (w.conflict) continue;
      D.fila = D.fila.slice(n); D.fila.forEach(o => applyOp(dados, o));
      D.dados = dados; await saveLocal();
      if (!D.fila.length) break;
    }
    if (D.fila.length) throw new Error(t('não foi possível gravar (outro dispositivo estava a gravar)'));
    setSync('ok');
  } catch (e) {
    if (e.code === 'login') { mostrarLogin(e.message); return; }
    setSync('err', e.message);
  }
  render();
}
function setSync(s, msg) {
  D.sync = s; D.erro = msg || null; const el = $('sync');
  const n = D.fila.length;
  el.className = 'sync' + (s === 'err' ? ' err' : '');
  if (s === 'teste') { el.className='sync'; el.innerHTML=t('📱 Modo local — dados guardados neste telemóvel'); return; }
  el.innerHTML = s === 'a' ? '<span class="spin"></span> '+t('A sincronizar…')
    : s === 'err' ? '⚠ ' + (n ? t('{n} alteração(ões) por enviar',{n}) : t('Sem ligação')) + ' — ' + t('tocar para tentar')
    : t('☁ Sincronizado com o OneDrive');
}
$('sync').onclick = () => sync();

/* ---- ficheiros locais pendentes (fotos tiradas sem rede) ---- */
// Na versão web (iPhone) as fotos ficam no IndexedDB do navegador
const IDB = {
  db: null,
  open(){ if (this.db) return Promise.resolve(this.db); return new Promise((res,rej)=>{ const r=indexedDB.open('despesas-km',1); r.onupgradeneeded=()=>r.result.createObjectStore('fotos'); r.onsuccess=()=>{ this.db=r.result; res(r.result); }; r.onerror=()=>rej(r.error); }); },
  async run(mode, fn){ const db=await this.open(); return new Promise((res,rej)=>{ const tx=db.transaction('fotos',mode); const st=tx.objectStore('fotos'); let out; const rq=fn(st); if(rq) rq.onsuccess=()=>{ out=rq.result; }; tx.oncomplete=()=>res(out); tx.onerror=()=>rej(tx.error); }); },
  put(k,v){ return this.run('readwrite', st=>st.put(v,k)); },
  get(k){ return this.run('readonly', st=>st.get(k)); },
  del(k){ return this.run('readwrite', st=>st.delete(k)); },
};
async function guardarPend(id, blob) {
  if (!FS) { D.webBlobs[id] = blob; try { await IDB.put(id, await blob.arrayBuffer()); } catch (_) {} return 'web:' + id; }
  const data = u8ToB64(new Uint8Array(await blob.arrayBuffer()));
  const r = await FS.writeFile({ path: `pend/${id}`, data, directory: 'DATA', recursive: true });
  return r.uri;
}
async function lerPend(ref) {
  if (ref.startsWith('web:')) { const id=ref.slice(4); if (D.webBlobs[id]) return new Uint8Array(await D.webBlobs[id].arrayBuffer()); const ab=await IDB.get(id); if (!ab) throw new Error('foto não encontrada'); D.webBlobs[id]=new Blob([ab],{type:'image/jpeg'}); return new Uint8Array(ab); }
  // 1) pelo mesmo caminho que mostra as miniaturas
  try { const r = await fetch(Cap.convertFileSrc(ref)); if (r.ok) { const u8 = new Uint8Array(await r.arrayBuffer()); if (u8.length) return u8; } } catch (_) {}
  // 2) pelo plugin de ficheiros
  const id = ref.split('/').pop();
  const r = await FS.readFile({ path: `pend/${id}`, directory: 'DATA' });
  if (r.data instanceof Blob) return new Uint8Array(await r.data.arrayBuffer());
  return b64(String(r.data).replace(/^data:[^,]*,/, '').replace(/\s/g, ''));
}
async function apagarPend(ref) {
  if (ref.startsWith('web:')) { delete D.webBlobs[ref.slice(4)]; try { await IDB.del(ref.slice(4)); } catch (_) {} return; }
  try { await FS.deleteFile({ path: `pend/${ref.split('/').pop()}`, directory: 'DATA' }); } catch (_) {}
}
const pendSrc = ref => { try { if (ref.startsWith('web:')) { const b=D.webBlobs[ref.slice(4)]; return b ? URL.createObjectURL(b) : ''; } return Cap.convertFileSrc(ref); } catch (_) { return ''; } };

/* ================= Estado da interface ================= */
const S = { mes: isoDay(new Date()).slice(0,7), view: 'gastos' };
const DEF_CFG = { nome:'', fNome:'', mat:'', para:'' };
function cfg(){ const c=Object.assign({}, DEF_CFG, D.dados.cfg); const mat=(c.mat||'').toUpperCase().trim();
  const MES_RE=/\b(enero|febrero|marzo|abril|mayo|junio|julio|agosto|septiembre|octubre|noviembre|diciembre|janeiro|fevereiro|março|maio|junho|julho|setembro|outubro|novembro|dezembro)\b/gi;
  const limpa=x=>String(x||'').replace(/\.xlsx$/i,'').replace(/_/g,' ').replace(/^\s*gastos\s*/i,'').replace(MES_RE,'').replace(/\b20\d\d\b/g,'').replace(/[_\s]+/g,' ').trim();
  const fn=limpa(c.fNome) || (c.nome||'').trim().split(/\s+/).pop() || '';
  return { ...c, mat, titKm: mat?`Mapa coche ${mat} (KMS)`:'Mapa coche (KMS)',
    fG: fn?`Gastos ${fn}`:'Gastos', fK: mat?`MAPA kms -${mat.replace(/[^A-Z0-9]/g,'')} -`:'MAPA kms -' }; }
const cfgOk = () => !!(D.dados.cfg && D.dados.cfg.nome && D.dados.cfg.mat);

function toast(msg, ms=2800){ const e=$('toast'); e.textContent=msg; e.style.display='block'; clearTimeout(toast._t); toast._t=setTimeout(()=>e.style.display='none',ms); }
function banner(msg, err){ const b=$('banner'); if(!msg){b.classList.add('hidden');return} b.textContent=msg; b.className='banner'+(err?' err':''); }
function ask(txt, yes=t('Confirmar')){ return new Promise(res=>{ $('dlgTxt').textContent=txt; $('dlgYes').textContent=yes; $('dlg').classList.add('on');
  const done=v=>{ $('dlg').classList.remove('on'); $('dlgYes').onclick=$('dlgNo').onclick=null; res(v); };
  $('dlgYes').onclick=()=>done(true); $('dlgNo').onclick=()=>done(false); }); }

const TITLES = {gastos:'Despesas', km:'Mapa de km', rel:'Relatório', cfg:'Definições'};
document.querySelectorAll('.tabs button').forEach(b => b.onclick = () => show(b.dataset.v));
function show(v){ S.view=v; document.querySelectorAll('.tabs button').forEach(b=>b.classList.toggle('on',b.dataset.v===v));
  ['gastos','km','rel','cfg'].forEach(k=>$('v-'+k).classList.toggle('hidden',k!==v)); $('ttl').textContent=t(TITLES[v]);
  document.querySelector('.mnav').style.visibility = v==='cfg'?'hidden':'visible'; render(true); }
$('mPrev').onclick=()=>{S.mes=addMonth(S.mes,-1);render(true)};
$('mNext').onclick=()=>{S.mes=addMonth(S.mes,1);render(true)};

const gastosTodos = () => Object.values(D.dados.gastos);
function gastosMes(mes){ return gastosTodos().filter(g=>g.mes===mes).sort((a,b)=> (a.data||'').localeCompare(b.data||'') || (a.criado||0)-(b.criado||0)); }
function render(full){
  $('mLbl').textContent = mesLabel(S.mes);
  if (S.view==='gastos') renderGastos();
  if (S.view==='km') { if (full || !$('kList').contains(document.activeElement)) renderKm(); else refreshKm(); }
  if (S.view==='rel') renderRel(full);
  if (S.view==='cfg' && (full || !$('v-cfg').contains(document.activeElement))) renderCfg();
}

/* ---- miniaturas do OneDrive (cache) ---- */
const thumbs = {};
function thumbFor(g, img){
  const pend = D.fila.find(o=>o.t==='gasto'&&o.g.id===g.id&&o.pend);
  if (pend) { const u = pendSrc(pend.pend); if (u) img.src = u; else if (pend.pend.startsWith('web:')) lerPend(pend.pend).then(()=>{ const v=pendSrc(pend.pend); if (v) img.src=v; }).catch(()=>{}); return; }
  if (thumbs[g.foto]) { img.src = thumbs[g.foto]; return; }
  if (D.teste) return;
  MS.drive.thumb(full(g.foto)).then(u=>{ if(u){ thumbs[g.foto]=u; img.src=u; } }).catch(()=>{});
}

function renderGastos(){
  const L = gastosMes(S.mes);
  $('gTot').textContent = eur(L.reduce((s,g)=>s+(g.valor||0),0));
  $('gCnt').textContent = t(L.length===1?'{n} despesa':'{n} despesas',{n:L.length}) + (L.length>27?t(' · máx. 27 na folha!'):'');
  const box = $('gList'); box.innerHTML='';
  if (!L.length){ box.innerHTML='<div class="empty">'+t('Ainda sem despesas em {mes}.',{mes:mesLabel(S.mes)})+'<br>'+t('Toque em “Fotografar talão”.')+'</div>'; return; }
  for (const g of L){
    const it=document.createElement('div'); it.className='item';
    let th;
    if (g.foto && g.tipo!=='pdf'){ th=document.createElement('img'); th.className='thumb'; th.alt=''; thumbFor(g, th); }
    else { th=document.createElement('div'); th.className='thumb'; th.textContent = g.tipo==='pdf'?'PDF':'—'; }
    const tx=document.createElement('div'); tx.className='t';
    const l1=document.createElement('div'); l1.textContent=g.desc||CAT[g.cat]?.desc||'—';
    const l2=document.createElement('div'); l2.className='mute'; l2.textContent=fmtD(g.data)+' · '+t(CAT[g.cat]?.nome||g.cat);
    if (g.data && g.mes!==g.data.slice(0,7)){ const tg=document.createElement('span'); tg.className='tag'; tg.textContent=t('data de {mes}',{mes:mesLabel(g.data.slice(0,7))}); l2.appendChild(tg); }
    tx.append(l1,l2);
    const v=document.createElement('div'); v.className='v'; v.textContent=eur(g.valor);
    it.append(th,tx,v); it.onclick=()=>openSheet(g); box.appendChild(it);
  }
}

/* ================= Km ================= */
function semanasDoMes(mes){
  const [y,m]=mes.split('-').map(Number); const out=[]; let cur=null;
  for (let d=1; d<=new Date(y,m,0).getDate(); d++){
    const dt=new Date(y,m-1,d), wd=dt.getDay();
    if (wd===1 || !cur){ if(cur && cur.ini) out.push(cur); cur={ini:null,fim:null}; }
    if (wd>=1 && wd<=5){ if(!cur.ini) cur.ini=isoDay(dt); cur.fim=isoDay(dt); }
  }
  if (cur && cur.ini) out.push(cur);
  return out.map(s=>({...s, loc:'', kmIni:'', kmFim:''}));
}
function ultimoKm(mes){
  const ks=D.dados.kms; const meses=Object.keys(ks).filter(k=>k<mes).sort().reverse();
  for (const k of meses){ const s=(ks[k].semanas||[]).filter(x=>x.kmFim!==''&&x.kmFim!=null); if(s.length) return Number(s[s.length-1].kmFim); }
  return null;
}
function semanasView(mes){
  const rec=D.dados.kms[mes]; const sem = rec ? rec.semanas.map(s=>({...s})) : semanasDoMes(mes);
  let prev = ultimoKm(mes);
  for (const s of sem){
    s.iniAuto = (s.kmIni===''||s.kmIni==null);
    s.kmIniEf = s.iniAuto ? prev : Number(s.kmIni);
    s.total = (s.kmFim!==''&&s.kmFim!=null&&s.kmIniEf!=null) ? Number(s.kmFim)-s.kmIniEf : null;
    if (s.kmFim!==''&&s.kmFim!=null) prev=Number(s.kmFim);
  }
  return sem;
}
function renderKm(){
  const sem=semanasView(S.mes); const box=$('kList'); box.innerHTML='';
  const hoje=isoDay(new Date());
  sem.forEach((s,i)=>{
    const w=document.createElement('div'); w.className='wk'+(hoje>=s.ini && hoje<=addDays(s.fim,2)?' now':'');
    w.innerHTML=`<h3><span>${t('Semana {n}',{n:i+1})}</span><button class="btn" style="padding:2px 8px;font-size:12px" data-del>✕</button></h3>
      <div class="row2"><div class="f"><label>De</label><input type="date" data-k="ini"></div><div class="f"><label>A</label><input type="date" data-k="fim"></div></div>
      <div class="f"><label>Localização</label><input data-k="loc" placeholder="ex.: Lisboa - Cascais - Sintra"></div>
      <div class="row3"><div class="f"><label>Km início</label><input inputmode="numeric" data-k="kmIni"></div><div class="f"><label>Km fim</label><input inputmode="numeric" data-k="kmFim"></div><div class="tot"></div></div>`;
    w.querySelector('[data-k=ini]').value=s.ini||''; w.querySelector('[data-k=fim]').value=s.fim||'';
    w.querySelector('[data-k=loc]').value=s.loc||'';
    w.querySelector('[data-k=kmIni]').value = s.iniAuto?'':s.kmIni;
    w.querySelector('[data-k=kmFim]').value=s.kmFim??'';
    w.querySelectorAll('[data-k]').forEach(inp=>inp.onchange=()=>{ const k=inp.dataset.k; let v=inp.value.trim(); if(k==='kmIni'||k==='kmFim'){ v=v.replace(/\D/g,''); v=v===''?'':Number(v);} updWeek(i,k,v); });
    w.querySelector('[data-del]').onclick=async()=>{ if(await ask(t('Remover a semana {n}?',{n:i+1}),t('Remover'))) { const L=baseSem(); L.splice(i,1); saveKm(L, true); } };
    box.appendChild(w);
  });
  if(!sem.length) box.innerHTML='<div class="empty">Sem linhas.</div>';
  refreshKm();
}
function refreshKm(){
  const sem=semanasView(S.mes); const ws=$('kList').querySelectorAll('.wk');
  if (ws.length!==sem.length) { renderKm(); return; }
  sem.forEach((s,i)=>{ const w=ws[i]; w.querySelector('.tot').textContent = s.total!=null ? s.total.toLocaleString(I18N.locale)+' km' : '';
    w.querySelector('[data-k=kmIni]').placeholder = s.iniAuto && s.kmIniEf!=null ? String(s.kmIniEf)+t(' (auto)') : ''; });
  $('kTot').textContent=sem.reduce((a,s)=>a+(s.total||0),0).toLocaleString(I18N.locale)+' km';
  $('kInfo').textContent = t('{a} de {b} semanas',{a:sem.filter(s=>s.total!=null).length,b:sem.length});
}
function baseSem(){ const rec=D.dados.kms[S.mes]; return (rec?rec.semanas:semanasDoMes(S.mes)).map(({ini,fim,loc,kmIni,kmFim})=>({ini,fim,loc,kmIni,kmFim})); }
function updWeek(i,k,v){ const L=baseSem(); L[i][k]=v; saveKm(L); }
$('kAdd').onclick=()=>{ const L=baseSem(); const last=L[L.length-1]; const d=last?addDays(last.fim,3):S.mes+'-01'; L.push({ini:d,fim:d,loc:'',kmIni:'',kmFim:''}); saveKm(L, true); };
$('kReset').onclick=async()=>{ if(await ask(t('Substituir as linhas deste mês pelas semanas de {mes}? Os km introduzidos serão perdidos.',{mes:mesLabel(S.mes)}),t('Repor'))) saveKm(semanasDoMes(S.mes), true); };
function saveKm(L, full){ op({t:'km', mes:S.mes, semanas:L}); if(full) renderKm(); }

/* ================= Relatório + email ================= */
let mailMes=null;
function renderRel(full){
  const L=gastosMes(S.mes); const tb=$('rSum'); tb.innerHTML='';
  let tot=0;
  for (const [k,nome] of CATS){ const s=L.filter(g=>g.cat===k).reduce((a,g)=>a+(g.valor||0),0); if(!s) continue; tot+=s;
    const tr=document.createElement('tr'); tr.innerHTML='<td></td><td></td>'; tr.cells[0].textContent=t(nome); tr.cells[1].textContent=eur(s); tb.appendChild(tr); }
  const tr=document.createElement('tr'); tr.className='t'; tr.innerHTML='<td>Total a pagar</td><td></td>'; tr.cells[1].textContent=eur(tot); tb.appendChild(tr);
  const sem=semanasView(S.mes); const km=sem.reduce((a,s)=>a+(s.total||0),0); $('rKm').textContent=km.toLocaleString(I18N.locale)+' km';
  const w=[]; if(L.length>27) w.push(t('⚠ {n} despesas: a folha só tem 27 linhas — as restantes ficam de fora do Excel.',{n:L.length}));
  if(L.some(g=>!g.valor)) w.push(t('⚠ Há despesas sem valor.'));
  if(sem.some(s=>s.total==null)) w.push(t('⚠ Há semanas sem km final.'));
  $('rWarn').textContent=w.join(' ');
  try{ renderStats(); }catch(e){ console.error(e); }
  const c=cfg(); const [y,m]=S.mes.split('-').map(Number); const M=XG.MESES_ES[m-1];
  if (full || mailMes!==S.mes){ mailMes=S.mes;
    $('mTo').value=c.para||''; $('mSub').value=`Gastos y Km ${M} ${y} - ${c.nome}`;
    $('mBody').value=`Hola,\n\nAdjunto la copia de los gastos de ${M} ${y}.\nLos originales los entrego en mano.\nGracias.`; }
  $('mailCard').classList.toggle('hidden', D.teste); $('dSave').classList.toggle('hidden', D.teste); $('olCard').classList.toggle('hidden', !D.teste);
  $('olTo').textContent = cfg().para || t('(defina em Definições)');
  const env=(D.dados.envios||{})[S.mes];
  $('olStat').textContent = env && env.tipo==='outlook' ? t('Último envio preparado em {d}',{d:new Date(env.quando).toLocaleString(I18N.locale)}) : '';
  $('mStat').textContent = env ? t('{e} em {d} para {p}',{e:t(env.tipo==='rascunho'?'Rascunho criado':'✓ Enviado'),d:new Date(env.quando).toLocaleString(I18N.locale),p:env.para}) : '';
}
function nomesFicheiros(){ const c=cfg(); const [y,m]=S.mes.split('-').map(Number); const M=XG.MESES_ES[m-1];
  return { g:`${c.fG} ${M} ${y}.xlsx`, k:`${c.fK} ${M} ${y}.xlsx`, p:`Gastos de ${M} ${y}.pdf`, ano:String(y) }; }
async function xlsxGastos(){ const c=cfg(); return XG.gerarGastos(JSZip, b64(TPL_G), { nome:c.nome, mes:S.mes, gastos:gastosMes(S.mes).map(g=>({data:g.data,cat:g.cat,desc:g.desc,valor:g.valor||0})) }); }
async function xlsxKm(){ const c=cfg(); const sem=semanasView(S.mes).map(s=>{ const temFim=s.kmFim!==''&&s.kmFim!=null; return {ini:s.ini,fim:s.fim,loc:s.loc,kmIni:temFim?(s.kmIniEf??''):'',kmFim:s.kmFim}; });
  return XG.gerarKm(JSZip, b64(TPL_K), { nome:c.nome, mes:S.mes, semanas:sem, titulo:c.titKm }); }
const safeTxt = s => String(s||'').replace(/[  ]/g,' ').replace(/[^\x20-\x7E¡-ÿ€]/g,'');
async function bytesFoto(g){
  const pend = D.fila.find(o=>o.t==='gasto'&&o.g.id===g.id&&o.pend);
  return pend ? lerPend(pend.pend) : MS.drive.bytes(full(g.foto));
}
async function reencode(u8){ // volta a gravar a imagem como JPEG normal
  const bmp=await createImageBitmap(new Blob([u8]));
  const c=document.createElement('canvas'); c.width=bmp.width; c.height=bmp.height; c.getContext('2d').drawImage(bmp,0,0);
  const b=await new Promise(r=>c.toBlob(r,'image/jpeg',0.85)); return new Uint8Array(await b.arrayBuffer());
}
async function pdfTaloes(prog){
  const { PDFDocument, StandardFonts, rgb } = PDFLib;
  const pdf=await PDFDocument.create(); const font=await pdf.embedFont(StandardFonts.Helvetica);
  const L=gastosMes(S.mes).filter(g=>g.foto);
  const PW=841.89, PH=595.28, M=20, GAP=14, N=3, SW=(PW-2*M-(N-1)*GAP)/N, SH=PH-2*M-14;
  let page=null, slot=N, i=0; const falhas=[];
  for (const g of L){
    prog && prog(t('A juntar talões {i}/{n}…',{i:++i,n:L.length}));
    let bytes; try{ bytes=await bytesFoto(g); }catch(e){ falhas.push(fmtD(g.data)+' ('+(e.message||e)+')'); continue; }
    if (g.tipo==='pdf'){
      try{ const src=await PDFDocument.load(bytes,{ignoreEncryption:true}); (await pdf.copyPages(src, src.getPageIndices())).forEach(p=>pdf.addPage(p)); slot=N; }catch(e){ falhas.push(fmtD(g.data)+' (PDF)'); }
      continue;
    }
    let im; try{ im=await pdf.embedJpg(bytes); }catch(e){ try{ im=await pdf.embedPng(bytes);}catch(_){ try{ im=await pdf.embedJpg(await reencode(bytes)); }catch(e3){ falhas.push(fmtD(g.data)+' (imagem)'); continue; } } }
    const legenda=safeTxt(`${fmtD(g.data)} · ${g.desc||''} · ${eur(g.valor)}`);
    if (im.width/im.height >= 0.55){ // fatura A4 ou documento largo: página vertical só para ele
      const pg=pdf.addPage([PH,PW]); const AW=PH-2*M, AH=PW-2*M-14;
      const k=Math.min(AW/im.width, AH/im.height); const w=im.width*k, h=im.height*k;
      pg.drawImage(im,{x:(PH-w)/2, y:PW-M-h, width:w, height:h});
      try{ pg.drawText(legenda,{x:M, y:M-6, size:8, font, color:rgb(.4,.4,.4)}); }catch(_){}
      slot=N; continue;
    }
    if (slot>=N){ page=pdf.addPage([PW,PH]); slot=0; }
    const x0=M+slot*(SW+GAP); const k=Math.min(SW/im.width, SH/im.height); const w=im.width*k, h=im.height*k;
    page.drawImage(im,{x:x0+(SW-w)/2, y:PH-M-h, width:w, height:h});
    try{ page.drawText(legenda,{x:x0, y:M-6, size:8, font, color:rgb(.4,.4,.4)}); }catch(_){}
    slot++;
  }
  if (!pdf.getPageCount()) pdf.addPage([PW,PH]);
  if (falhas.length) throw new Error(t('não consegui juntar {n} talão(ões) ao PDF: {l}',{n:falhas.length,l:falhas.join(', ')}));
  return pdf.save();
}
const XLSX_MIME='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
async function gerarFicheiros(prog){
  if (!cfgOk()) { show('cfg'); throw new Error(t('Preencha primeiro os seus dados.')); }
  const n=nomesFicheiros();
  prog(t('A gerar Excel…')); const g=await xlsxGastos(), k=await xlsxKm();
  const p=await pdfTaloes(prog);
  return [{name:n.g,type:XLSX_MIME,data:g},{name:n.k,type:XLSX_MIME,data:k},{name:n.p,type:'application/pdf',data:p}];
}
async function partilhar(prog){
  const files=await gerarFicheiros(prog);
  if (!Share || !FS) return oferecerPartilhaWeb(files, $('mSub').value);
  prog(t('A preparar…'));
  const uris=[];
  for (const f of files){ const r=await FS.writeFile({ path:`relatorio/${f.name}`, data:u8ToB64(f.data), directory:'CACHE', recursive:true }); uris.push(r.uri); }
  await Share.share({ title:$('mSub').value, files:uris, dialogTitle:'Partilhar relatório' });
}
async function gerarEGuardar(prog){
  if (D.teste) throw new Error(t('No modo local use "Enviar pelo Outlook" ou "Partilhar ficheiros".'));
  const n=nomesFicheiros();
  const [fg,fk,fp]=await gerarFicheiros(prog); const g=fg.data, k=fk.data, p=fp.data;
  prog(t('A guardar no OneDrive…'));
  const dir=`${D.pasta}/${n.ano}`;
  await MS.drive.put(`${dir}/${n.g}`, g, XLSX_MIME);
  await MS.drive.put(`${dir}/${n.k}`, k, XLSX_MIME);
  await MS.drive.put(`${dir}/${n.p}`, p, 'application/pdf');
  return [{name:n.g,type:XLSX_MIME,data:g},{name:n.k,type:XLSX_MIME,data:k},{name:n.p,type:'application/pdf',data:p}];
}
async function comBotao(btn, fn){ const t0=btn.innerHTML; btn.disabled=true; const st=$('mStat');
  const prog=s=>{ btn.innerHTML='<span class="spin"></span> '+s; };
  try{ await fn(prog); }catch(e){ if(e.code==='login') mostrarLogin(e.message); else { st.textContent=t('Erro: {m}',{m:e.message}); toast(t('Erro: {m}',{m:e.message}), 5000); } }
  finally{ btn.disabled=false; btn.innerHTML=t0; } }
const escH = s => String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
async function enviar(tipo){
  const to=$('mTo').value.trim(); if(!/^[^@\s]+@[^@\s]+\.[^@\s]+/.test(to)){ toast(t('Endereço de email inválido.')); return; }
  if (tipo==='enviar' && !(await ask(t('Enviar o relatório de {mes} para {to}?',{mes:mesLabel(S.mes),to}),t('Enviar')))) return;
  await comBotao($(tipo==='enviar'?'mSend':'mDraft'), async prog=>{
    await sync(); if (D.fila.length) throw new Error(t('Há alterações por sincronizar — verifique a ligação à internet.'));
    const files=await gerarEGuardar(prog);
    prog(t(tipo==='enviar'?'A enviar email…':'A criar rascunho…'));
    const html=$('mBody').value.split(/\n{2,}/).map(p=>'<p>'+escH(p).replace(/\n/g,'<br>')+'</p>').join('');
    await MS.mail({ to, subject:$('mSub').value.trim(), html, files, enviar: tipo==='enviar' });
    const env=Object.assign({}, D.dados.envios||{}, {[S.mes]:{quando:Date.now(), para:to, tipo: tipo==='enviar'?'enviado':'rascunho'}});
    await op({t:'envios', envios:env});
    toast(t(tipo==='enviar'?'Email enviado ✓':'Rascunho guardado no Outlook ✓')); renderRel();
  });
}
$('mSend').onclick=()=>enviar('enviar');
$('mDraft').onclick=()=>enviar('rascunho');
$('dShare').onclick=e=>comBotao(e.currentTarget, async prog=>{ await partilhar(prog); });
$('dSave').onclick=e=>comBotao(e.currentTarget, async prog=>{ await sync(); await gerarEGuardar(prog); toast(t('Ficheiros guardados no OneDrive ✓')); });



/* ---- Estatísticas do mês (médias, km, comparação com o mês anterior) ---- */
const fmtKm = n => Math.round(n).toLocaleString(I18N.locale)+' km';
function diasUteis(ini, fim){ let n=0; if(!ini||!fim) return 0; const d=new Date(ini+'T12:00'), f=new Date(fim+'T12:00'); while(d<=f){ const w=d.getDay(); if(w>=1&&w<=5) n++; d.setDate(d.getDate()+1); } return n; }
function statsMes(mes){
  const L=gastosMes(mes); const porCat={};
  for (const g of L){ const c=porCat[g.cat]||(porCat[g.cat]={n:0,tot:0,min:Infinity,max:0}); const v=g.valor||0; c.n++; c.tot+=v; c.min=Math.min(c.min,v); c.max=Math.max(c.max,v); }
  const sem=semanasView(mes).filter(s=>s.total!=null);
  const km=sem.reduce((a,s)=>a+s.total,0), dias=sem.reduce((a,s)=>a+diasUteis(s.ini,s.fim),0);
  return { porCat, km, semanas:sem.length, dias, total:L.reduce((a,g)=>a+(g.valor||0),0) };
}
function delta(a, b, fmt){ if(!b) return ''; const d=a-b; if(Math.abs(d)<0.005) return ' (=)'; return ` (${d>0?'+':'−'}${fmt(Math.abs(d))})`; }
function renderStats(){
  const tb=$('rStats'); tb.innerHTML='';
  const st=statsMes(S.mes), ant=statsMes(addMonth(S.mes,-1));
  const linha=(rot, val, sub)=>{ const tr=document.createElement('tr'); tr.innerHTML='<td></td><td></td>'; tr.cells[0].textContent=rot; tr.cells[1].textContent=val; if(sub){ const s=document.createElement('div'); s.className='mute'; s.textContent=sub; tr.cells[0].appendChild(s); } tb.appendChild(tr); };
  const com=st.porCat.comidas, comA=ant.porCat.comidas;
  if (com){ const m=com.tot/com.n; linha(t('🍽️ Refeição média'), eur(m)+(comA?delta(m, comA.tot/comA.n, eur):''), (com.n===1 ? t('1 refeição') : t('{n} refeições · mais barata {min} · mais cara {max}',{n:com.n,min:eur(com.min),max:eur(com.max)}))); }
  for (const [k,nome] of CATS){ if(k==='comidas') continue; const c=st.porCat[k]; if(!c) continue;
    linha(t(nome), eur(c.tot), c.n>1 ? t('{n} despesas · média {m}',{n:c.n,m:eur(c.tot/c.n)}) : t('1 despesa')); }
  if (st.km){
    linha(t('🚗 Km do mês'), fmtKm(st.km)+delta(st.km, ant.km, fmtKm), t('{n} semana(s) com km',{n:st.semanas}));
    if (st.semanas) linha(t('Média por semana'), fmtKm(st.km/st.semanas));
    const gas=st.porCat.gasoil; if (gas) linha(t('⛽ Gasóleo por 100 km'), eur(gas.tot/st.km*100));
  }
  if (!tb.rows.length) linha(t('Sem dados neste mês'), '');
  $('rStatsNota').textContent = (ant.total||ant.km) ? t('Entre parênteses: diferença para {mes}.',{mes:mesLabel(addMonth(S.mes,-1))}) : '';
}

/* ---- Partilha na versão web (iPhone): a folha de partilha só abre com um toque, por isso pede confirmação ---- */
function oferecerPartilhaWeb(files, titulo){
  const fs=files.map(f=>new File([f.data], f.name, {type:f.type}));
  if (!(navigator.canShare && navigator.canShare({files:fs}))){ descarregar(files); return Promise.resolve(); }
  return new Promise(res=>{
    $('dlgTxt').textContent=t('Ficheiros prontos: {l}',{l:files.map(f=>f.name).join(', ')}); $('dlgYes').textContent=t('Partilhar'); $('dlg').classList.add('on');
    const fim=()=>{ $('dlg').classList.remove('on'); $('dlgYes').onclick=$('dlgNo').onclick=null; res(); };
    $('dlgYes').onclick=()=>{ navigator.share({files:fs, title:titulo}).catch(e=>{ if(e && e.name!=='AbortError') descarregar(files); }).finally(fim); };
    $('dlgNo').onclick=fim;
  });
}
function descarregar(files){ files.forEach(f=>{ const a=document.createElement('a'); a.href=URL.createObjectURL(new Blob([f.data],{type:f.type})); a.download=f.name; document.body.appendChild(a); a.click(); a.remove(); }); }

/* ---- Modo local: enviar pelo Outlook do telemóvel ---- */
async function partilharFicheiros(files, titulo, texto){
  if (!Share || !FS) return oferecerPartilhaWeb(files, titulo);
  const uris=[];
  for (const f of files){ const r=await FS.writeFile({ path:`partilha/${f.name}`, data:u8ToB64(f.data instanceof Uint8Array?f.data:new Uint8Array(f.data)), directory:'CACHE', recursive:true }); uris.push(r.uri); }
  const o={ title:titulo, files:uris, dialogTitle:titulo }; if (texto) o.text=texto;
  await Share.share(o);
}
$('olSend').onclick=e=>comBotao(e.currentTarget, async prog=>{
  const para=cfg().para||'';
  try{ if(para) await navigator.clipboard.writeText(para); }catch(_){}
  const files=await gerarFicheiros(prog);
  prog(t('A abrir…'));
  if (para) toast(t('Endereço {p} copiado — cole no campo "Para" do Outlook.',{p:para}), 7000);
  await partilharFicheiros(files, $('mSub').value.trim(), $('mBody').value);
  const env=Object.assign({}, D.dados.envios||{}, {[S.mes]:{quando:Date.now(), para, tipo:'outlook'}});
  await op({t:'envios', envios:env});
});

/* ---- Cópia de segurança (todas as despesas, fotos, km e definições) ---- */
async function gerarCopia(prog){
  const z=new JSZip(); const fotos={}; const L=gastosTodos(); let i=0; const falhas=[];
  for (const g of L){ if(!g.foto) continue; prog(t('A juntar fotos {i}/{n}…',{i:++i,n:L.length}));
    try{ const b=await bytesFoto(g); const nome=`fotos/${g.id}.${g.tipo==='pdf'?'pdf':'jpg'}`; z.file(nome,b); fotos[g.id]=nome; }catch(_){ falhas.push(fmtD(g.data)); } }
  z.file('backup.json', JSON.stringify({ app:'despesas-km', versao:1, criado:new Date().toISOString(), dados:D.dados, fotos }));
  prog(t('A comprimir…'));
  const data=await z.generateAsync({type:'uint8array'});
  if (falhas.length) toast(t('Atenção: {n} foto(s) não entraram na cópia ({l}).',{n:falhas.length,l:falhas.join(', ')}), 7000);
  return {name:`Copia Despesas Km ${isoDay(new Date())}.zip`, type:'application/zip', data};
}
// Guarda ficheiros na pasta Documentos/Despesas Km do telemóvel
async function guardarNoTelemovel(files){
  if (!FS){ descarregar(files); return 'Transferências'; }
  for (const f of files) await FS.writeFile({ path:`Despesas Km/${f.name}`, data:u8ToB64(f.data), directory:'DOCUMENTS', recursive:true });
  return IOS ? 'Ficheiros › No iPhone › Despesas & Km' : 'Documentos/Despesas Km';
}
$('bkSave').onclick=e=>comBotao(e.currentTarget, async prog=>{
  const f=await gerarCopia(prog);
  await partilharFicheiros([f], 'Cópia de segurança — Despesas & Km');
  await MS.store.set('ultimaCopia', Date.now()); renderCfg();
});
$('bkLocal').onclick=e=>comBotao(e.currentTarget, async prog=>{
  const f=await gerarCopia(prog);
  const onde=await guardarNoTelemovel([f]);
  await MS.store.set('ultimaCopia', Date.now()); renderCfg();
  toast(t('Cópia guardada em {o} ({f})',{o:t(onde),f:f.name}), 7000);
});
$('dLocal').onclick=e=>comBotao(e.currentTarget, async prog=>{
  const files=await gerarFicheiros(prog);
  const onde=await guardarNoTelemovel(files);
  toast(t('Ficheiros guardados em {o}',{o:t(onde)}), 7000);
});
$('bkFile').onchange=async e=>{
  const f=e.target.files[0]; e.target.value=''; if(!f) return;
  let z, b;
  try{ z=await JSZip.loadAsync(f); b=JSON.parse(await z.file('backup.json').async('string')); if(b.app!=='despesas-km') throw 0; }
  catch(_){ toast(t('Este ficheiro não é uma cópia de segurança da app.')); return; }
  const n=Object.keys(b.dados.gastos||{}).length;
  if(!(await ask(t('Restaurar a cópia de {d} ({n} despesas)? Os dados atuais deste telemóvel serão substituídos.',{d:new Date(b.criado).toLocaleString(I18N.locale),n}),t('Restaurar')))) return;
  try{
    for (const o of D.fila) if (o.pend) await apagarPend(o.pend);
    D.dados=VAZIO(); D.fila=[];
    const push=o=>{ D.fila.push(o); applyOp(D.dados,o); };
    if (b.dados.cfg) push({t:'cfg', cfg:b.dados.cfg});
    for (const [mes,k] of Object.entries(b.dados.kms||{})) push({t:'km', mes, semanas:k.semanas});
    for (const g of Object.values(b.dados.gastos||{})){
      const o={t:'gasto', g};
      const nome=(b.fotos||{})[g.id];
      if (nome && z.file(nome)){ const u8=await z.file(nome).async('uint8array'); o.pend=await guardarPend(g.id, new Blob([u8])); if(!g.foto) g.foto=fotoPath(g.mes, g.id, g.tipo==='pdf'?'pdf':'jpg'); }
      push(o);
    }
    if (b.dados.envios) push({t:'envios', envios:b.dados.envios});
    await saveLocal(); toast(t('Cópia restaurada: {n} despesas',{n})); render(true); sync();
  }catch(err){ toast(t('Erro ao restaurar: {m}',{m:err.message||err})); }
};

/* ================= Definições ================= */
function renderCfg(){ MS.store.get('ultimaCopia').then(tm=>{ $('bkInfo').textContent = tm ? t('Última cópia: {d}',{d:new Date(tm).toLocaleString(I18N.locale)}) : t('Ainda não fez nenhuma cópia de segurança.'); }); $('cLigar').classList.toggle('hidden', !D.teste); $('cLogout').textContent = t(D.teste ? 'Apagar todos os dados deste telemóvel' : 'Terminar sessão'); if (D.teste) $('cConta').textContent=t('Modo local: os dados ficam neste telemóvel. Faça uma cópia de segurança no fim de cada mês. Se um dia ligar a conta Microsoft, tudo é enviado para o OneDrive.'); $('cPastaCard').classList.toggle('hidden', D.teste); const c=Object.assign({},DEF_CFG,D.dados.cfg); $('cNome').value=c.nome||''; $('cFNome').value=c.fNome||''; $('cMat').value=c.mat||''; $('cPara').value=c.para||'';
  $('cPasta').value=D.pasta||''; $('cWelcome').classList.toggle('hidden', cfgOk()); prevCfg(); $('ver').textContent=APP_CONFIG.versao; if (AppP) AppP.getInfo().then(i=>{ if(i&&i.version) $('ver').textContent=i.version+(i.build?' ('+i.build+')':''); }).catch(()=>{}); }
function lerCfgForm(){ return { nome:$('cNome').value.trim(), fNome:$('cFNome').value.trim(), mat:$('cMat').value.trim().toUpperCase(), para:$('cPara').value.trim() }; }
function prevCfg(){ const old=D.dados.cfg; D.dados.cfg=lerCfgForm(); const n=nomesFicheiros(); D.dados.cfg=old; $('cPrev').textContent=t('Ficheiros: {g} · {k}',{g:n.g,k:n.k}); }
['cNome','cFNome','cMat'].forEach(id=>$(id).addEventListener('input',prevCfg));
$('cSave').onclick=async()=>{ const c=lerCfgForm();
  if(!c.nome||!c.mat){ toast(t('Preencha pelo menos o nome e a matrícula.')); return; }
  if(c.para && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(c.para)){ toast(t('Email de destino inválido.')); return; }
  await op({t:'cfg', cfg:c}); toast(t('Guardado')); show('gastos'); };
$('cFind').onclick=async e=>{ const b=e.currentTarget; b.disabled=true; try{ const p=await MS.drive.findFolder('Mapa de Gastos'); if(p){ $('cPasta').value=p; toast(t('Encontrada: {p}',{p})); } else toast(t('Não encontrei — escreva o caminho.')); }catch(err){ toast(t('Erro: {m}',{m:err.message})); } b.disabled=false; };
$('cPastaSave').onclick=async()=>{ const p=$('cPasta').value.trim().replace(/^\/+|\/+$/g,''); if(!p){ toast(t('Indique a pasta.')); return; }
  if (D.fila.length && !(await ask(t('Há alterações por sincronizar na pasta atual. Mudar mesmo assim?'),t('Mudar')))) return;
  D.pasta=p; await MS.store.set('pasta', p); D.dados=VAZIO(); D.fila=[]; await saveLocal(); toast(t('Pasta: {p}',{p})); await sync(); render(true); };
$('cLigar').onclick=async()=>{ if(!MS.configurado()){ toast(t('A ligação à Microsoft ainda não está configurada nesta versão.')); return; } MS.login().catch(e=>toast(e.message)); };
$('cLogout').onclick=async()=>{ if (D.teste){ if(!(await ask(t('Apagar TODAS as despesas, fotos e km deste telemóvel? Não é possível desfazer (a não ser com uma cópia de segurança).'),t('Apagar tudo')))) return; for(const o of D.fila) if(o.pend) await apagarPend(o.pend); await MS.store.del('dados'); await MS.store.del('fila'); await MS.store.del('modo'); location.reload(); return; } if(!(await ask(t('Terminar sessão neste telemóvel?'),t('Terminar')))) return; await MS.logout(); await MS.store.del('dados'); await MS.store.del('fila'); await MS.store.del('pasta'); location.reload(); };

/* ================= Captura de despesas ================= */
let ED=null;
function fillMesSelect(sel, val){ sel.innerHTML=''; const base=val||S.mes; for(let k=-3;k<=2;k++){ const m=addMonth(base,k); const o=document.createElement('option'); o.value=m; o.textContent=mesLabel(m); sel.appendChild(o);} sel.value=base; }
$('eCat').innerHTML = CATS.map(c=>`<option value="${c[0]}">${t(c[1])}</option>`).join('');
$('eCat').onchange=()=>{ const d=$('eDesc'); if(!d.value || CATS.some(c=>c[2]===d.value) || d.value==='Cena') d.value=CAT[$('eCat').value].desc; };
$('eData').onchange=()=>{ const v=$('eData').value; if(v && ED && !ED.mesManual) fillMesSelect($('eMes'), v.slice(0,7)); };
$('eMes').onchange=()=>{ if(ED) ED.mesManual=true; };
function defaultDate(){ const h=isoDay(new Date()); return h.slice(0,7)===S.mes ? h : S.mes+'-01'; }
function openSheet(g){
  if (g) ED = { ...g, mesManual:true, existe:true };
  const img=$('shImg'); img.classList.add('hidden'); $('shPdf').classList.add('hidden'); $('shAi').classList.add('hidden');
  if (ED.previewUrl){ img.src=ED.previewUrl; img.classList.remove('hidden'); }
  else if (ED.foto && ED.tipo!=='pdf'){ thumbFor(ED, img); img.classList.remove('hidden'); }
  if (ED.tipo==='pdf') $('shPdf').classList.remove('hidden');
  $('eData').value=ED.data||''; $('eValor').value=ED.valor!=null?String(ED.valor).replace('.',','):'';
  $('eCat').value=ED.cat||'comidas'; $('eDesc').value=ED.desc||'';
  fillMesSelect($('eMes'), ED.mes || (ED.data?ED.data.slice(0,7):S.mes));
  $('eDel').classList.toggle('hidden', !ED.existe);
  $('sh').classList.add('on');
}
function closeSheet(){ $('sh').classList.remove('on'); ED=null; }
$('eCancel').onclick=async()=>{ if(ED && ED.novoPend) await apagarPend(ED.novoPend); closeSheet(); };
$('btnManual').onclick=()=>{ ED={id:uid(), tipo:'none', data:defaultDate()}; openSheet(); };

// Reduz, melhora o contraste (fundo branco, texto escuro) e grava em JPEG
async function compress(blob){
  let bmp; try{ bmp=await createImageBitmap(blob,{imageOrientation:'from-image'}); }catch(e){ bmp=await new Promise((r,j)=>{const i=new Image(); i.onload=()=>r(i); i.onerror=j; i.src=URL.createObjectURL(blob);}); }
  const W=bmp.width, H=bmp.height, k=Math.min(1,2400/Math.max(W,H));
  const c=document.createElement('canvas'); c.width=Math.round(W*k); c.height=Math.round(H*k);
  const x=c.getContext('2d'); x.fillStyle='#fff'; x.fillRect(0,0,c.width,c.height); x.drawImage(bmp,0,0,c.width,c.height);
  try { autoNiveis(x, c.width, c.height); } catch(_) {}
  return await new Promise(r=>c.toBlob(r,'image/jpeg',0.85));
}
function autoNiveis(ctx, w, h){
  const img=ctx.getImageData(0,0,w,h), d=img.data, hist=new Uint32Array(256);
  for (let i=0;i<d.length;i+=16) hist[(d[i]*77+d[i+1]*150+d[i+2]*29)>>8]++;   // amostra 1 em cada 4 píxeis
  let tot=0; for (const v of hist) tot+=v;
  let acc=0, lo=0, hi=255;
  for (let v=0; v<256; v++){ acc+=hist[v]; if (acc>=tot*0.01){ lo=v; break; } }
  acc=0; for (let v=255; v>=0; v--){ acc+=hist[v]; if (acc>=tot*0.25){ hi=v; break; } } // o papel ocupa a maior parte: o seu tom passa a branco
  if (hi-lo < 40) return;
  const lut=new Uint8ClampedArray(256);
  for (let v=0; v<256; v++){ let u=(v-lo)/(hi-lo); u=Math.min(1,Math.max(0,u)); lut[v]=Math.round(255*Math.pow(u,1.15)); }
  for (let i=0;i<d.length;i+=4){ d[i]=lut[d[i]]; d[i+1]=lut[d[i+1]]; d[i+2]=lut[d[i+2]]; }
  ctx.putImageData(img,0,0);
}
async function novaImagem(blob){
  let jpg; try{ jpg=await compress(blob); }catch(e){ toast(t('Não consegui abrir a imagem.')); return; }
  const id=uid(); const ref=await guardarPend(id, jpg);
  ED={id, tipo:'img', novoPend:ref, previewUrl:URL.createObjectURL(jpg), data:defaultDate(), cat:'comidas', desc:'Comida'};
  openSheet(); lerTalao(ED, ref);
}
// Scanner de documentos do Google: deteta os cantos do talão, endireita e recorta o fundo
async function scannerPronto(){
  if (!DocScan) return false;
  if (IOS) return true; // VisionKit da Apple: sempre disponível
  try{
    const r=await DocScan.isGoogleDocumentScannerModuleAvailable();
    if (r && r.available) return true;
    toast(t('A preparar o scanner (só na 1.ª vez)…'), 6000);
    await DocScan.installGoogleDocumentScannerModule();
    for (let i=0;i<40;i++){ await new Promise(r=>setTimeout(r,1500)); const a=await DocScan.isGoogleDocumentScannerModuleAvailable(); if(a&&a.available) return true; }
  }catch(_){}
  return false;
}
async function digitalizar(){
  const r = IOS ? await DocScan.scanDocument({ maxNumDocuments:1, responseType:'imageFilePath' })
                : await DocScan.scanDocument({ resultFormats:'JPEG', pageLimit:1, galleryImportAllowed:true, scannerMode:'FULL' });
  if (r && r.status==='cancel') return null;
  let uri=r && r.scannedImages && r.scannedImages[0];
  if (uri && IOS && !/^(file|https?|capacitor):/.test(uri)) uri='file://'+uri;
  if (!uri) return null;
  return await (await fetch(Cap.convertFileSrc(uri))).blob();
}
$('btnCam').onclick=async()=>{
  if (await scannerPronto()){
    try{ const blob=await digitalizar(); if(blob) await novaImagem(blob); return; }
    catch(e){ if(/cancel/i.test(e.message||'')) return; toast(t('Scanner indisponível — a usar a câmara.')); }
  }
  if (!Camera){ const i=document.createElement('input'); i.type='file'; i.accept='image/*'; i.capture='environment'; i.onchange=()=>i.files[0]&&novaImagem(i.files[0]); i.click(); return; }
  try{
    const r=await Camera.takePhoto({ quality:85, correctOrientation:true });
    const blob=await (await fetch(r.webPath || Cap.convertFileSrc(r.uri))).blob();
    await novaImagem(blob);
  }catch(e){ if(!/cancel/i.test(e.message||'')) toast(t('Câmara: {m}',{m:e.message||e})); }
};
$('inFile').onchange=async e=>{ const f=e.target.files[0]; e.target.value=''; if(!f) return;
  if (f.type==='application/pdf'){ const id=uid(); const ref=await guardarPend(id, f); ED={id, tipo:'pdf', novoPend:ref, data:defaultDate()}; openSheet(); return; }
  novaImagem(f); };

let tessWorker=null;
async function ocrWeb(blob){
  if (!window.Tesseract) await new Promise((res,rej)=>{ const s=document.createElement('script'); s.src='https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.min.js'; s.onload=res; s.onerror=()=>rej(new Error('sem ligação')); document.head.appendChild(s); });
  if (!tessWorker) tessWorker = await Tesseract.createWorker(['por','spa']);
  // reduzir para acelerar
  const bmp=await createImageBitmap(blob); const k=Math.min(1,1600/Math.max(bmp.width,bmp.height));
  const c=document.createElement('canvas'); c.width=Math.round(bmp.width*k); c.height=Math.round(bmp.height*k); c.getContext('2d').drawImage(bmp,0,0,c.width,c.height);
  const r=await tessWorker.recognize(c);
  return { text: r.data.text };
}
async function lerTalao(ed, ref){
  const web = !TR || ref.startsWith('web:');
  if (web && !(D.webBlobs[ref.slice(4)])) return;
  const ai=$('shAi'); ai.className='ai'; ai.innerHTML='<span class="spin"></span> '+t('A ler o talão…');
  try{
    let res;
    if (web) res=await ocrWeb(D.webBlobs[ref.slice(4)]);
    else { try{ res=await TR.processImage({ path: ref }); }catch(e1){ res=await TR.processImage({ path: ref.replace(/^file:\/\//,'') }); } }
    if (ED!==ed) return;
    const r=OCR.parse(OCR.textoDeResultado(res));
    const lidos=[];
    if (r.data){ $('eData').value=r.data; if(!ed.mesManual) fillMesSelect($('eMes'), r.data.slice(0,7)); lidos.push('data'); }
    if (r.total!=null){ $('eValor').value=r.total.toFixed(2).replace('.',','); lidos.push('valor'); }
    if (r.cat!=='varios'){ $('eCat').value=r.cat; lidos.push('categoria'); }
    $('eDesc').value=r.desc; ed.comerciante=r.comerciante||null;
    ai.textContent = lidos.length ? t('✓ Lido: {l} — confirme.',{l:lidos.map(x=>t(x)).join(', ')+(r.comerciante?' ('+r.comerciante+')':'')}) : t('Não consegui ler — preencha à mão.');
    if(!lidos.length) ai.className='ai warn';
  }catch(e){ if (ED!==ed) return; ai.className='ai warn'; ai.textContent=t('Não consegui ler automaticamente — preencha à mão.'); }
}

$('eSave').onclick=async()=>{
  const ed=ED; if(!ed) return;
  const valor=parseNum($('eValor').value), data=$('eData').value;
  if(!data){ toast(t('Indique a data.')); return; }
  if(valor==null){ toast(t('Indique o valor.')); return; }
  const mes=$('eMes').value;
  const g={ id:ed.id, data, mes, valor, cat:$('eCat').value, desc:$('eDesc').value.trim()||CAT[$('eCat').value].desc,
    tipo: ed.tipo, foto: ed.foto || (ed.novoPend ? fotoPath(mes, ed.id, ed.tipo==='pdf'?'pdf':'jpg') : null),
    comerciante: ed.comerciante||null, criado: ed.criado||Date.now() };
  const o={t:'gasto', g}; if (ed.novoPend) o.pend=ed.novoPend;
  closeSheet(); await op(o); toast(t('Despesa guardada'));
  if (mes!==S.mes){ S.mes=mes; render(true); }
};
$('eDel').onclick=async()=>{
  const ed=ED; if(!ed) return;
  if(!(await ask(t('Apagar esta despesa e a foto?'),t('Apagar')))) return;
  closeSheet(); await op({t:'del', id:ed.id, foto:ed.foto||null}); toast(t('Apagada'));
};

/* ================= Arranque ================= */
I18N.iniciar();
$('cLang').value=I18N.pref;
$('cLang').onchange=()=>{ I18N.setPref($('cLang').value); location.reload(); };

function mostrarLogin(msg){ $('main').classList.add('hidden'); $('tabs').classList.add('hidden'); $('login').classList.remove('hidden'); $('loginErr').textContent=msg||''; }
function mostrarApp(){ $('login').classList.add('hidden'); $('main').classList.remove('hidden'); $('tabs').classList.remove('hidden'); }
$('btnTeste').onclick=async()=>{ await MS.store.set('modo','teste'); entrarTeste(); };
async function entrarTeste(){ D.teste=true; mostrarApp(); setSync('teste'); if(!cfgOk()) show('cfg'); else render(true); }
$('btnLogin').onclick=()=>{ $('loginErr').textContent=''; MS.login().catch(e=>$('loginErr').textContent=e.message); };
window.addEventListener('ms-erro', e=>{ mostrarLogin(e.detail); });

let arrancou=false;
async function depoisDoLogin(){
  if (arrancou) return; arrancou=true;
  if (D.teste){ D.teste=false; await MS.store.del('modo'); }
  mostrarApp();
  D.pasta = await MS.store.get('pasta');
  if (!D.pasta){
    setSync('a');
    try{ D.pasta = await MS.drive.findFolder('Mapa de Gastos'); }catch(_){}
    D.pasta = D.pasta || 'Mapa de Gastos';
    await MS.store.set('pasta', D.pasta);
  }
  try{ const me=await MS.me(); $('cConta').textContent=t('Sessão: {n}',{n:(me.displayName||'')+' · '+(me.mail||me.userPrincipalName||'')}); }catch(_){}
  await sync();
  if (!cfgOk()) show('cfg'); else render(true);
}

(async()=>{
  D.dados = Object.assign(VAZIO(), await MS.store.get('dados') || {});
  D.fila = await MS.store.get('fila') || [];
  render(true);
  const modo = await MS.store.get('modo');
  if (!MS.configurado()){
    if (modo==='teste') { entrarTeste(); return; }
    mostrarLogin(''); $('loginTxt').textContent=t('A ligação à conta Microsoft da empresa ainda não está ativa nesta versão. Pode usar a app em modo local: os dados ficam no telemóvel e os relatórios são enviados pelo Outlook do telemóvel.'); $('btnLogin').disabled=true; return; }
  const ok = await MS.init(()=>depoisDoLogin());
  if (ok) depoisDoLogin(); else if (modo==='teste') entrarTeste(); else mostrarLogin('');
  if (AppP) AppP.addListener('resume', ()=>{ if(D.pasta) sync(); });
})();
