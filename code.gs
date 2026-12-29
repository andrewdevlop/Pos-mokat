/** MOKAT POS Cloud Bridge — Google Apps Script
 * Deploy as Web App: Execute as Me, access Anyone.
 * Set API_TOKEN below to a long random secret and use the same value in both tablets.
 */
const API_TOKEN = 'Mokat123';
const ROOT_FOLDER_NAME = 'MOKAT POS - DATA PUSAT';

function doPost(e) {
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (!validToken_(payload.token)) return json_({ok:false, message:'Unauthorized'});
    if (!payload.data || !payload.branchId || !payload.branchName) return json_({ok:false, message:'Data cabang tidak lengkap'});
    const root = getOrCreateFolder_(DriveApp.getRootFolder(), ROOT_FOLDER_NAME);
    const branch = findBranchFolder_(root, String(payload.branchId), String(payload.branchName))
      || getOrCreateFolder_(root, 'CABANG_' + safeName_(payload.branchId) + ' - ' + safeName_(payload.branchName));
    const now = new Date();
    const year = getOrCreateFolder_(branch, Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy'));
    const month = getOrCreateFolder_(year, Utilities.formatDate(now, Session.getScriptTimeZone(), 'MM - MMMM'));
    const stamp = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyyMMdd_HHmmss');
    const fileName = 'BACKUP_' + safeName_(payload.branchId) + '_' + stamp + '.json';
    const record = {format:'MOKAT_CLOUD_BACKUP_V1', branchId:String(payload.branchId), branchName:String(payload.branchName), backedUpAt:now.toISOString(), data:payload.data};
    month.createFile(fileName, JSON.stringify(record), MimeType.PLAIN_TEXT);
    return json_({ok:true, branchName:payload.branchName, fileName:fileName, backedUpAt:now.toISOString()});
  } catch (err) {
    return json_({ok:false, message:String(err)});
  }
}

// JSONP is used by the browser dashboard to avoid cross-origin restrictions.
function doGet(e) {
  const p = (e && e.parameter) || {};
  const callback = /^[A-Za-z_$][0-9A-Za-z_$\.]*$/.test(p.callback || '') ? p.callback : '';
  let result;
  try {
    if (String(p.action||'').indexOf('qr')===0) result = handleQrGet_(p);
    else if (!validToken_(p.token)) throw new Error('Unauthorized');
    else if (p.action === 'status') result = {ok:true, service:'MOKAT Drive Bridge', rootFolder:ROOT_FOLDER_NAME};
    else if (p.action === 'report') result = buildReport_(p.from || '', p.to || '');
    else if (p.action === 'restoreLatest') { const latest = latestBackupForBranch_(String(p.branchId || '')); if (!latest) throw new Error('Backup cabang tidak ditemukan'); result = {ok:true, backup:latest}; }
    else throw new Error('Action tidak dikenal');
  } catch (err) { result = {ok:false, message:String(err)}; }
  const body = JSON.stringify(result);
  return callback
    ? ContentService.createTextOutput(callback + '(' + body + ');').setMimeType(ContentService.MimeType.JAVASCRIPT)
    : ContentService.createTextOutput(body).setMimeType(ContentService.MimeType.JSON);
}


/* ================= MOKAT QR SELF ORDER V1 =================
 * Orders are stored separately from sales. They become sales only after POS checkout.
 * Public actions: qrMenu, qrSubmit, qrCall, qrBill. Staff actions require API_TOKEN.
 */
const QR_DB_FOLDER = 'MOKAT QR SELF ORDER';
const QR_DB_FILE = 'qr-orders-and-menus.json';
function qrFile_(){const root=getOrCreateFolder_(DriveApp.getRootFolder(),QR_DB_FOLDER),it=root.getFilesByName(QR_DB_FILE);return it.hasNext()?it.next():root.createFile(QR_DB_FILE,JSON.stringify({menus:{},orders:[]}),MimeType.PLAIN_TEXT);}
function qrDb_(){try{return JSON.parse(qrFile_().getBlob().getDataAsString()||'{"menus":{},"orders":[]}');}catch(e){return {menus:{},orders:[]};}}
function qrSave_(db){qrFile_().setContent(JSON.stringify(db));}
function qrParseData_(v){const raw=String(v||'');try{return JSON.parse(raw);}catch(e){return JSON.parse(decodeURIComponent(raw));}}
function handleQrGet_(p){const lock=LockService.getScriptLock();lock.waitLock(15000);try{return handleQrGetUnlocked_(p);}finally{lock.releaseLock();}}
function handleQrGetUnlocked_(p){
  const action=String(p.action||''), branch=String(p.branchId||'').slice(0,100), table=String(p.table||'').slice(0,40), db=qrDb_();
  if(action==='qrMenu'){const m=db.menus[branch];return m?{ok:true,menu:m,branchId:branch,table}:{ok:false,message:'Menu QR cabang belum dipublikasikan dari POS.'};}
  if(action==='qrSubmit'||action==='qrCall'||action==='qrBill'){
    if(!branch||!table)throw new Error('Cabang atau nomor meja tidak valid.');
    const session=String(p.session||('QR-'+branch+'-'+table)).slice(0,140), now=new Date().toISOString();
    let order=db.orders.find(x=>x.branchId===branch&&x.table===table&&x.status!=='closed');
    if(!order){order={id:'QR-'+Utilities.getUuid().slice(0,8).toUpperCase(),session,branchId:branch,table,status:'open',items:[],createdAt:now,updatedAt:now,events:[]};db.orders.push(order);}
    if(action==='qrSubmit'){
      let payload={};try{payload=qrParseData_(p.data);}catch(e){throw new Error('Data pesanan tidak valid.');}
      const items=Array.isArray(payload.items)?payload.items:[];if(!items.length)throw new Error('Pilih minimal satu menu.');
      items.forEach(i=>{const name=String(i.name||'').slice(0,100),qty=Math.max(1,Math.min(30,Number(i.qty)||1)),price=Math.max(0,Number(i.price)||0);if(!name) return;const old=order.items.find(x=>x.name===name&&Number(x.price)===price);if(old)old.qty+=qty;else order.items.push({name,qty,price});});
      order.note=String(payload.note||'').slice(0,300);order.events.push({type:'order',at:now});
    } else if(action==='qrCall') order.events.push({type:'waiter',at:now});
    else {order.billRequested=true;order.events.push({type:'bill',at:now});}
    order.updatedAt=now;qrSave_(db);return {ok:true,orderId:order.id,status:order.status,message:action==='qrBill'?'Permintaan bill diterima.':action==='qrCall'?'Waiter dipanggil.':'Pesanan terkirim ke kasir.'};
  }
  if(action==='qrPublish'){
    if(!validToken_(p.token))throw new Error('Unauthorized');if(!branch)throw new Error('ID cabang kosong.');
    let payload={};try{payload=qrParseData_(p.data);}catch(e){throw new Error('Menu tidak valid.');}
    db.menus[branch]={branchName:String(payload.branchName||'MOKAT').slice(0,100),items:(payload.items||[]).filter(x=>Number(x.price)>0).map(x=>({name:String(x.name).slice(0,100),category:String(x.category||'Menu'),price:Number(x.price),photo:String(x.photo||'').slice(0,500)})),updatedAt:new Date().toISOString()};qrSave_(db);return {ok:true,count:db.menus[branch].items.length};
  }
  if(action==='qrPoll'){
    if(!validToken_(p.token))throw new Error('Unauthorized');return {ok:true,orders:db.orders.filter(x=>x.branchId===branch&&x.status!=='closed').map(x=>({...x}))};
  }
  if(action==='qrClose'){
    if(!validToken_(p.token))throw new Error('Unauthorized');const o=db.orders.find(x=>x.id===String(p.orderId||''));if(o){o.status='closed';o.closedAt=new Date().toISOString();qrSave_(db);}return {ok:true};
  }
  throw new Error('QR action tidak dikenal.');
}


function latestBackupForBranch_(branchId) {
  if (!branchId) return null;
  const root = getOrCreateFolder_(DriveApp.getRootFolder(), ROOT_FOLDER_NAME);
  const folders = root.getFolders();
  while (folders.hasNext()) {
    const folder = folders.next();
    const latest = latestBackupInTree_(folder);
    if (latest && String(latest.branchId || '') === branchId) return latest;
  }
  return null;
}

function findBranchFolder_(root, branchId, branchName) {
  const wantedName = normalizeBranchName_(branchName);
  const folders = root.getFolders();
  let nameMatch = null;
  while (folders.hasNext()) {
    const folder = folders.next();
    const latest = latestBackupInTree_(folder);
    if (!latest) continue;
    if (String(latest.branchId || '') === branchId) return folder;
    if (!nameMatch && normalizeBranchName_(latest.branchName) === wantedName) nameMatch = folder;
  }
  return nameMatch;
}
function normalizeBranchName_(s) {
  return String(s || '').replace(/^cabang\\s+/i, '').replace(/^(?:mokat\\s+)+/i, '').trim().toLowerCase();
}

function buildReport_(from, to) {
  const root = getOrCreateFolder_(DriveApp.getRootFolder(), ROOT_FOLDER_NAME);
  const folders = root.getFolders();
  const branches = [];
  while (folders.hasNext()) {
    const branchFolder = folders.next();
    const latest = latestBackupInTree_(branchFolder);
    if (!latest) continue;
    const db = latest.data || {};
    const inRange = x => { const d = String(x.date || ''); return (!from || d >= from) && (!to || d <= to); };
    const sales = (db.sales || []).filter(inRange);
    const expenses = (db.expenses || []).filter(inRange);
    const refunds = (db.refunds || []).filter(inRange);
    const movements = (db.cashMovements || []).filter(inRange);
    const cancelledRecords = (db.cancellations || db.cancelledSales || []).filter(inRange);
    const cancelled = sales.filter(s => s.cancelled || s.status === 'batal' || s.status === 'cancelled');
    const paid = sales.filter(s => !cancelled.includes(s));
    const revenue = paid.reduce((a,s)=>a+Number(s.total||0),0);
    const payment = {};
    const shifts = {};
    paid.forEach(s => { const k=String(s.shift||'Tidak diketahui'); if(!shifts[k])shifts[k]={count:0,total:0}; shifts[k].count++; shifts[k].total+=Number(s.total||0); });
    paid.forEach(s => { const k=String(s.method||'Tidak diketahui'); if(!payment[k])payment[k]={count:0,total:0}; payment[k].count++; payment[k].total+=Number(s.total||0); });
    const refundTotal = refunds.reduce((a,x)=>a+Number(x.amount||x.total||0),0);
    const cashSales = paid.filter(s=>String(s.method||'').toLowerCase()==='tunai').reduce((a,s)=>a+Number(s.total||0),0);
    const cashExpenses = expenses.filter(x=>String(x.method||'').toLowerCase()==='tunai').reduce((a,x)=>a+Number(x.total||0),0);
    const cashIn = movements.filter(x=>String(x.type||'').toUpperCase()==='IN').reduce((a,x)=>a+Number(x.amount||0),0);
    const cashOut = movements.filter(x=>String(x.type||'').toUpperCase()==='OUT').reduce((a,x)=>a+Number(x.amount||0),0);
    branches.push({branchId:latest.branchId,branchName:latest.branchName,backedUpAt:latest.backedUpAt,revenue,receipts:paid.length,refundCount:refunds.length,refundTotal,cancelCount:cancelled.length+cancelledRecords.length,expenseTotal:expenses.reduce((a,x)=>a+Number(x.total||0),0),cashSales,cashExpenses,cashIn:cashSales+cashIn,cashOut:cashExpenses+cashOut,payment,shifts});
  }
  branches.sort((a,b)=>a.branchName.localeCompare(b.branchName));
  const total = branches.reduce((a,b)=>({shifts:Object.assign(a.shifts||{}, Object.fromEntries(Object.entries(b.shifts||{}).map(([k,v])=>[k,{count:(a.shifts?.[k]?.count||0)+v.count,total:(a.shifts?.[k]?.total||0)+v.total}]))),payment:Object.assign(a.payment||{}, Object.fromEntries(Object.entries(b.payment||{}).map(([k,v])=>[k,{count:(a.payment?.[k]?.count||0)+v.count,total:(a.payment?.[k]?.total||0)+v.total}]))),revenue:a.revenue+b.revenue,receipts:a.receipts+b.receipts,refundCount:a.refundCount+b.refundCount,refundTotal:a.refundTotal+b.refundTotal,cancelCount:a.cancelCount+b.cancelCount,expenseTotal:a.expenseTotal+b.expenseTotal,cashSales:a.cashSales+b.cashSales,cashExpenses:a.cashExpenses+b.cashExpenses,cashIn:a.cashIn+b.cashIn,cashOut:a.cashOut+b.cashOut}),{payment:{},shifts:{},revenue:0,receipts:0,refundCount:0,refundTotal:0,cancelCount:0,expenseTotal:0,cashSales:0,cashExpenses:0,cashIn:0,cashOut:0});
  return {ok:true,from,to,branches,total};
}

function latestBackupInTree_(folder) {
  let best = null;
  const files = folder.getFiles();
  while (files.hasNext()) {
    const f=files.next();
    if (!/\.json$/i.test(f.getName())) continue;
    try { const x=JSON.parse(f.getBlob().getDataAsString()); if(x.format==='MOKAT_CLOUD_BACKUP_V1' && (!best || new Date(x.backedUpAt)>new Date(best.backedUpAt))) best=x; } catch(e) {}
  }
  const subs=folder.getFolders();
  while(subs.hasNext()){const x=latestBackupInTree_(subs.next());if(x&&(!best||new Date(x.backedUpAt)>new Date(best.backedUpAt)))best=x;}
  return best;
}
function getOrCreateFolder_(parent,name){const it=parent.getFoldersByName(name);return it.hasNext()?it.next():parent.createFolder(name);}
function validToken_(t){return String(t||'')===API_TOKEN && API_TOKEN.indexOf('GANTI_')!==0;}
function safeName_(s){return String(s||'Cabang').replace(/[\\/:*?"<>|#%{}~&]/g,'_').substring(0,70);}
function json_(x){return ContentService.createTextOutput(JSON.stringify(x)).setMimeType(ContentService.MimeType.JSON);}
