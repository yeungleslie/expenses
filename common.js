// Shared by Personal Expense Entry and Personal Expense Statistic.
// Sign-in (Microsoft), Excel calls through Microsoft Graph, and small helpers.
// ---------- settings ----------
const SHARE_URL = 'https://1drv.ms/x/c/6f28595ea07e4130/IQCSHwqQNEfET5yM_uM2KONpAcJJegcpmGRQNRkVLpDm92M?e=DPDFIP';
const FILE_NAME = 'PA Working File.xlsx';
const SCOPES = ['Files.ReadWrite', 'User.Read'];
const GRAPH = 'https://graph.microsoft.com/v1.0';
const COLS = 'ABCDEFGHIJKLMNO'.split(''); // A Expense No ... O Angel?

const $ = id => document.getElementById(id);
const store = {
  get(k, d){ try{ const v = localStorage.getItem('exp.'+k); return v==null ? d : JSON.parse(v) }catch{ return d } },
  set(k, v){ try{ localStorage.setItem('exp.'+k, JSON.stringify(v)) }catch{} }
};
const toast = (msg, ms=2600) => { const t=$('toast'); t.textContent=msg; t.classList.add('show'); clearTimeout(toast.h); toast.h=setTimeout(()=>t.classList.remove('show'), ms) };
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const pad = n => String(n).padStart(2,'0');
const todayISO = () => { const d=new Date(); return `${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}` };
const sheetFor = iso => iso.slice(0,7);                       // 2026-12-21 -> 2026-12
const serial = iso => { const [y,m,d]=iso.split('-').map(Number); return Math.round((Date.UTC(y,m-1,d)-Date.UTC(1899,11,30))/864e5) };
const enc = s => encodeURIComponent(s).replace(/'/g, "''");

// ---------- auth ----------
const redirectUri = location.origin + location.pathname;
if($('redir')) $('redir').textContent = redirectUri;
let pca, account, freshSignIn = false;

async function initAuth(){
  const clientId = store.get('clientId', '');
  if(!clientId){ $('setup').classList.remove('hidden'); return false }
  pca = new msal.PublicClientApplication({
    auth:{ clientId, authority:'https://login.microsoftonline.com/consumers', redirectUri },
    cache:{ cacheLocation:'localStorage' }
  });
  await pca.initialize();
  const res = await pca.handleRedirectPromise().catch(e => { $('signinErr').textContent = e.message; return null });
  freshSignIn = !!res?.account;                       // true right after coming back from the Microsoft sign-in page
  account = res?.account || pca.getAllAccounts()[0];
  if(!account){ $('signin').classList.remove('hidden'); return false }
  pca.setActiveAccount(account);
  $('who').textContent = account.username;
  $('btnOut').classList.remove('hidden');
  return true;
}
async function token(){
  try{ return (await pca.acquireTokenSilent({scopes:SCOPES, account})).accessToken }
  catch(e){ await pca.acquireTokenRedirect({scopes:SCOPES, account}); throw e }
}
async function gRaw(path, opt={}, extra={}){
  const t = await token();
  for(let i=0;i<3;i++){
    const r = await fetch(path.startsWith('http') ? path : GRAPH+path, {
      ...opt, headers:{Authorization:'Bearer '+t,'Content-Type':'application/json',...extra,...(opt.headers||{})}
    });
    if(r.status===504 || r.status===429 || r.status===503){ await new Promise(s=>setTimeout(s, 800*(i+1))); continue }
    if(!r.ok){ let m=r.status+''; try{ m=(await r.json()).error?.message||m }catch{} const e = new Error(m); e.status = r.status; throw e }
    const body = (r.status===204 || r.status===202) ? '' : await r.text();   // some calls (sort) answer with an empty body
    return body ? JSON.parse(body) : null;
  }
  throw new Error('Excel is busy, try again');
}
// Excel workbook session: changes are saved as usual, and reads right after a write see the new row
let sess = null;
async function wbSession(){
  if(sess && Date.now() - sess.t < 4*60e3){ sess.t = Date.now(); return sess.id }
  try{ const r = await gRaw(`${W()}/createSession`, {method:'POST', body:JSON.stringify({persistChanges:true})}); sess = r?.id ? {id:r.id, t:Date.now()} : null }
  catch{ sess = null }
  return sess?.id;
}
async function g(path, opt={}){
  if(!wb || !path.includes('/workbook')) return gRaw(path, opt);
  const id = await wbSession();
  try{ return await gRaw(path, opt, id ? {'workbook-session-id': id} : {}) }
  catch(e){
    if(id && (e.status===404 || /session/i.test(e.message))){ sess = null; return gRaw(path, opt) }   // session expired: retry without it
    throw e;
  }
}

// ---------- workbook ----------
let wb = store.get('wb', null);     // {drive, id}
async function findWorkbook(){
  if(wb) return wb;
  try{
    const b64 = btoa(unescape(encodeURIComponent(SHARE_URL))).replace(/=+$/,'').replace(/\//g,'_').replace(/\+/g,'-');
    const it = await g(`/shares/u!${b64}/driveItem?$select=id,parentReference`);
    wb = {drive: it.parentReference.driveId, id: it.id};
  }catch{
    const s = await g(`/me/drive/root/search(q='${enc(FILE_NAME)}')?$select=id,name,parentReference`);
    const it = (s.value||[]).find(x => x.name === FILE_NAME);
    if(!it) throw new Error('Could not find '+FILE_NAME+' in your OneDrive');
    wb = {drive: it.parentReference.driveId, id: it.id};
  }
  store.set('wb', wb);
  return wb;
}
const W = () => `/drives/${wb.drive}/items/${wb.id}/workbook`;
const range = (sheet, addr) => `${W()}/worksheets('${enc(sheet)}')/range(address='${addr}')`;

// last used row = last non-empty cell in column A
async function lastRow(sheet){
  const r = await g(range(sheet,'A1:A3000') + '?$select=values');
  let last = 1;
  r.values.forEach((v,i) => { if(String(v[0]).trim()!=='') last = i+1 });
  return {last, colA: r.values.map(v => String(v[0]))};
}

// shift relative row refs (e.g. B31 -> B32, but not $A$66) for formulas copied from the row above
function shift(f, from, to){
  return f.split(/('[^']*'|"[^"]*")/).map((part,i) => i%2 ? part :
    part.replace(/(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(])/g, (m,a,c,b,n) => (!b && +n===from) ? `${a}${c}${b}${to}` : m)
  ).join('');
}

async function sheetNames(){
  let names = store.get('sheetNames', null);
  if(!names || Date.now() - (names.t||0) > 6*36e5){
    const r = await g(`${W()}/worksheets?$select=name`);
    names = {t: Date.now(), list: r.value.map(w => w.name)};
    store.set('sheetNames', names);
  }
  return names.list;
}

const money = n => n.toLocaleString('en-HK', {minimumFractionDigits:2, maximumFractionDigits:2});
const usd = n => '$' + money(n);
const numG = v => { const n = typeof v==='number' ? v : parseFloat(String(v).replace(/,/g,'')); return isFinite(n) ? n : 0 };
const sumG = vals => vals.filter(v => String(v[0]).trim()).reduce((s,v) => s + numG(v[6]), 0);
const monthLabel = (sheet, style='long') => new Date(+sheet.slice(0,4), +sheet.slice(5)-1, 1).toLocaleDateString('en-AU', {month:style, year:'numeric'});
const MMM = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'], DDD = ['Sun','Mon','Tue','Wed','Thu','Fri','Sat'];
const dayLabel = n => { const v = Number(n); if(!v) return String(n ?? ''); const d = new Date(Date.UTC(1899,11,30) + v*864e5); return `${DDD[d.getUTCDay()]}, ${d.getUTCDate()} ${MMM[d.getUTCMonth()]}` };
const isoFromSerial = n => { const d = new Date(Date.UTC(1899,11,30) + Number(n)*864e5); return `${d.getUTCFullYear()}-${pad(d.getUTCMonth()+1)}-${pad(d.getUTCDate())}` };
const addMonths = (sheet, k) => { const d = new Date(+sheet.slice(0,4), +sheet.slice(5)-1 + k, 1); return `${d.getFullYear()}-${pad(d.getMonth()+1)}` };

// every entry of a month sheet (rows 2 to the last Expense No), each with its sheet row number
async function readMonth(sheet){
  const {last} = await lastRow(sheet);
  if(last < 2) return [];
  const r = await g(range(sheet, `A2:O${last}`) + '?$select=values');
  return r.values.map((v,i) => ({v, row: i+2})).filter(x => String(x.v[0]).trim());
}

// Expense Type and Currency lists from the Control sheet (cached on this device)
async function getLists(){
  try{
    const c = await g(range('Control','A3:B40') + '?$select=values');
    const lists = {types: c.values.map(v=>String(v[0]).trim()).filter(Boolean), curr: c.values.map(v=>String(v[1]).trim()).filter(Boolean)};
    store.set('lists', lists); return lists;
  }catch(e){ const cached = store.get('lists', null); if(cached) return cached; throw new Error('Could not read the Control sheet: ' + e.message) }
}

// sign-in screens and buttons shared by both apps; start(app) runs once signed in
function bindAuth(){
  $('btnSaveId').addEventListener('click', () => {
    const v = $('clientId').value.trim();
    if(!/^[0-9a-f-]{36}$/i.test(v)) return toast("That doesn't look like a client ID");
    store.set('clientId', v); location.reload();
  });
  $('btnIn').addEventListener('click', () => pca.loginRedirect({scopes:SCOPES, prompt:'select_account'}));
  $('btnOut').addEventListener('click', () => { store.set('wb', null); pca.logoutRedirect({account}) });
}
async function boot(start){
  if('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(()=>{});
  bindAuth();
  try{
    if(!await initAuth()) return;
    await findWorkbook();
    await start();
  }catch(e){ toast(e.message, 6000) }
}

