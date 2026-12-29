/**
 * EHA WORKGROUP MONITORING - Google Apps Script backend
 * Source schedule and Prework sheet are READ ONLY. Operational data is stored in a separate spreadsheet.
 *
 * IMPORTANT SETUP:
 * 1) Set Script Properties: SOURCE_SPREADSHEET_ID, SOURCE_SHEET_NAME,
 *    OPS_SPREADSHEET_ID, SCHEDULE_START_DATE, ADMIN_USERNAME, ADMIN_PIN.
 * 2) SCHEDULE_START_DATE is the date represented by the first schedule column (D).
 *    Example based on the supplied screenshot: 2026-12-21. Verify before use.
 * 3) Run setupDatabase() once, then deploy as Web App.
 */
const CFG = {
  SOURCE_SPREADSHEET_ID: '1DTMtolrj7QnxdVukrfKkPDzu6TUe2zTbmx2iTfOlDcU',
  SOURCE_SHEET_NAME: 'REGULER EHA Desember - Januari',
  OPS_SPREADSHEET_ID: '', // leave blank to create a separate operational spreadsheet
  SCHEDULE_START_DATE: '2026-12-21', // VERIFY: date in first schedule column (D)
  FIRST_DATA_ROW: 3,
  FIRST_DATE_COL: 4,
  TEAM_COL: 1,
  EMPLOYEE_ID_COL: 2,
  NAME_COL: 3,
  PREWORK_SPREADSHEET_ID: '1Kt3djwWhcrF2h3qLsfl2vGV0GRVVBRwYDI1qORd9fZE',
  PREWORK_SHEET_NAME: '', // kosong = cari otomatis tab berjudul kolom Timestamp & OpsXXX
  PREWORK_OFFSET_MINUTES: 60,   // Timestamp Prework WIB -> WITA (+1 jam)
  PREWORK_WINDOW_MINUTES: 120,  // pengisian sah: 2 jam sebelum shift mulai
  SHIFT_START_HOUR: {1: 8, 2: 15, 3: 23, M: 12}, // WITA; M = Middle 12.00-21.00 (khusus Prework)
  PREWORK_SKIP_TEAMS: ['EHA Lead','SPV'], // tim yang tidak wajib Prework (nama tim di kolom A)
  GENDER_COLUMN: 'AJ', // kolom JK (L/P) di sheet jadwal
  TOKEN_TTL_SECONDS: 21600,
  BREAK_LIMIT_MINUTES: 60
};
const GROUPS = ['Shift Lead','PIC EHA','Admin EHA','PIC Floor','Central EHA','Decentral IN','Decentral OUT','Decentral HV','Decentral Bulky','Decentral Bag','Mobile EHA'];
const ABSENT_REASONS = ['Cuti','Sakit','Izin','Tanpa Ket'];
const TABS = {
  ATTENDANCE:['key','date','shift','employeeId','name','team','currentGroup','absenceReason','originGroup','breakStart','updatedAt','updatedBy'],
  BREAK_LOG:['breakId','date','shift','employeeId','name','originGroup','start','end','durationMinutes','startedBy','endedBy'],
  ACTIVITY_LOG:['time','date','shift','user','employeeId','name','action','from','to','reason'],
  USERS:['username','pinHash','role','active'],
  PREWORK_NOTE:['key','date','shift','employeeId','name','reason','updatedAt','updatedBy']
};
function doGet(e) {
  const p=e.parameter||{}, action=p.action||'';
  let result;
  try {
    if(action==='login') result=login_(p.username,p.pin);
    else {
      const user=auth_(p.token);
      if(action==='getBoard') result=getBoard_(user,p.date,p.shift);
      else if(action==='getPrework') result=getPrework_(p.date,p.shift);
      else if(action==='setPreworkReason') result=setPreworkReason_(user,p);
      else if(action==='movePerson') result=movePerson_(user,p);
      else if(action==='health') result={status:'ok'};
      else throw new Error('Aksi tidak dikenal.');
    }
  } catch(err) { result={ok:false,error:err.message||String(err)}; }
  result.ok = result.ok !== false;
  const json=JSON.stringify(result);
  if(p.callback) return ContentService.createTextOutput(p.callback+'('+json+');').setMimeType(ContentService.MimeType.JAVASCRIPT);
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}
function setupDatabase() {
  const props=PropertiesService.getScriptProperties();
  let id=props.getProperty('OPS_SPREADSHEET_ID')||CFG.OPS_SPREADSHEET_ID;
  if(!id){const ss=SpreadsheetApp.create('EHA Workgroup Monitoring - Operational Database');id=ss.getId();props.setProperty('OPS_SPREADSHEET_ID',id);}
  const ss=SpreadsheetApp.openById(id);
  Object.keys(TABS).forEach(name=>{
    let sh=ss.getSheetByName(name);if(!sh)sh=ss.insertSheet(name);
    if(sh.getLastRow()===0)sh.getRange(1,1,1,TABS[name].length).setValues([TABS[name]]);
    sh.setFrozenRows(1);
  });
  let users=ss.getSheetByName('USERS');
  if(users.getLastRow()===1){
    const username=props.getProperty('ADMIN_USERNAME')||'admin';
    const pin=props.getProperty('ADMIN_PIN');
    if(!pin)throw new Error('Isi Script Property ADMIN_PIN terlebih dahulu, lalu jalankan setupDatabase() lagi.');
    users.appendRow([username,sha256_(pin),'OWNER',true]);
  }
  Logger.log('Operational database: '+ss.getUrl());
}
function login_(username,pin){
  if(!username||!pin)throw new Error('Masukkan username dan PIN.');
  const ss=ops_(),sh=ss.getSheetByName('USERS'),data=sh.getDataRange().getValues();
  const row=data.slice(1).find(r=>String(r[0]).toLowerCase()===String(username).toLowerCase()&&String(r[1])===sha256_(pin)&&String(r[3]).toLowerCase()!=='false');
  if(!row)throw new Error('Username atau PIN salah / akun nonaktif.');
  const token=Utilities.getUuid().replace(/-/g,'')+Utilities.getUuid().replace(/-/g,'');
  CacheService.getScriptCache().put('auth_'+token,JSON.stringify({username:row[0],role:row[2]}),CFG.TOKEN_TTL_SECONDS);
  return {ok:true,token,username:row[0],role:row[2]};
}
function auth_(token){if(!token)throw new Error('Sesi login tidak ditemukan.');const v=CacheService.getScriptCache().get('auth_'+token);if(!v)throw new Error('Sesi berakhir. Silakan login kembali.');return JSON.parse(v);}
function getBoard_(user,date,shift){
  validateDateShift_(date,shift);
  const schedule=readSchedule_(date,Number(shift));
  const ss=ops_(),key=date+'|'+shift;
  const attendance=readObjects_(ss.getSheetByName('ATTENDANCE'));
  const breaks=readObjects_(ss.getSheetByName('BREAK_LOG')).filter(x=>x.date===date&&String(x.shift)===String(shift));
  const map={};attendance.filter(x=>x.key===key).forEach(x=>map[x.employeeId]=x);
  const people=schedule.map(p=>{
    const a=map[p.employeeId];
    return {employeeId:p.employeeId,name:p.name,team:p.team,currentGroup:a?a.currentGroup:'UNASSIGNED',
      absenceReason:a?a.absenceReason:'',originGroup:a?a.originGroup:'',breakStart:a?a.breakStart:''};
  });
  const events=readObjects_(ss.getSheetByName('ACTIVITY_LOG')).filter(x=>x.date===date&&String(x.shift)===String(shift)).slice(-150).reverse();
  return {ok:true,people,events,breaks};
}
function readSchedule_(date,shift){
  const props=PropertiesService.getScriptProperties();
  const sourceId=props.getProperty('SOURCE_SPREADSHEET_ID')||CFG.SOURCE_SPREADSHEET_ID;
  const sheetName=props.getProperty('SOURCE_SHEET_NAME')||CFG.SOURCE_SHEET_NAME;
  const start=props.getProperty('SCHEDULE_START_DATE')||CFG.SCHEDULE_START_DATE;
  const source=SpreadsheetApp.openById(sourceId),sh=source.getSheetByName(sheetName);
  if(!sh)throw new Error('Tab sumber tidak ditemukan: '+sheetName);
  const startDate=parseDate_(start),target=parseDate_(date);
  const offset=Math.round((target-startDate)/86400000);
  if(offset<0)throw new Error('Tanggal lebih awal dari tanggal awal jadwal yang dikonfigurasi.');
  const col=CFG.FIRST_DATE_COL+offset;
  const genderCol=columnNumber_(props.getProperty('GENDER_COLUMN')||CFG.GENDER_COLUMN);
  if(col>sh.getLastColumn()||col>=genderCol)throw new Error('Tanggal tidak tersedia pada kolom schedule.');
  const last=sh.getLastRow();if(last<CFG.FIRST_DATA_ROW)return [];
  const values=sh.getRange(CFG.FIRST_DATA_ROW,1,last-CFG.FIRST_DATA_ROW+1,col).getDisplayValues();
  const genders=genderCol<=sh.getLastColumn()?sh.getRange(CFG.FIRST_DATA_ROW,genderCol,values.length,1).getDisplayValues():[];
  sh.getRange(CFG.FIRST_DATA_ROW,CFG.TEAM_COL,values.length,1).getMergedRanges().forEach(m=>{
    const team=m.getDisplayValue();
    for(let i=m.getRow();i<=m.getLastRow();i++){const r=values[i-CFG.FIRST_DATA_ROW];if(r)r[CFG.TEAM_COL-1]=team;}
  });
  return values.map((r,i)=>({gender:String(genders[i]?genders[i][0]:'').trim().toUpperCase(),team:String(r[CFG.TEAM_COL-1]||'').trim(),employeeId:String(r[CFG.EMPLOYEE_ID_COL-1]||'').trim(),name:String(r[CFG.NAME_COL-1]||'').trim(),shift:String(r[col-1]||'').trim()}))
    .filter(r=>r.employeeId&&r.name&&r.shift===String(shift))
    .map(r=>({team:r.team,employeeId:r.employeeId,name:r.name,gender:r.gender}));
}
function columnNumber_(letters){return String(letters).trim().toUpperCase().split('').reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);}
/**
 * Daftar Prework per shift (tanpa tim yang tidak wajib Prework). Alokasi MP tidak memakai fungsi ini.
 * Middle (M) = karyawan shift 2 dengan JK P; Shift 2 Prework = shift 2 selain JK P.
 */
function preworkSchedule_(date,shift){
  const s=String(shift);
  const list=readSchedule_(date,s==='M'?2:Number(s)).filter(p=>!skipPrework_(p.team));
  if(s!=='M'&&s!=='2')return list;
  const female=p=>p.gender==='P'||p.gender==='PEREMPUAN';
  return list.filter(p=>female(p)===(s==='M'));
}
/** 'EHA Lead', 'Lead EHA', 'EHA LEADER', 'SPV EHA' dianggap cocok; huruf besar/kecil diabaikan. */
function skipPrework_(team){
  const words=String(team).toLowerCase().split(/[^a-z0-9]+/);
  return CFG.PREWORK_SKIP_TEAMS.some(name=>name.toLowerCase().split(' ').every(t=>words.some(w=>w.indexOf(t)===0)));
}
/** Cocokkan karyawan terjadwal dengan data Prework (sheet Prework hanya dibaca). */
function getPrework_(date,shift){
  validatePreworkShift_(date,shift);
  const schedule=preworkSchedule_(date,shift);
  const entries=readPrework_();
  const reasons={},sh=ops_().getSheetByName('PREWORK_NOTE');
  readObjects_(sh).forEach(x=>reasons[x.key]=x.reason);
  const people=schedule.map(p=>{
    const r=checkPrework_(entries[opsKey_(p.employeeId)]||[],date,shift);
    return {employeeId:p.employeeId,name:p.name,team:p.team,prework:r.stamp,done:r.done,note:r.note,
      reason:reasons[date+'|'+shift+'|'+p.employeeId]||''};
  });
  return {ok:true,people};
}
/** Hasil: {nomorOps: ['yyyy-MM-dd HH:mm:ss' (WIB), ...]} */
function readPrework_(){
  const props=PropertiesService.getScriptProperties();
  const id=props.getProperty('PREWORK_SPREADSHEET_ID')||CFG.PREWORK_SPREADSHEET_ID;
  const name=props.getProperty('PREWORK_SHEET_NAME')||CFG.PREWORK_SHEET_NAME;
  const ss=SpreadsheetApp.openById(id),tz=ss.getSpreadsheetTimeZone();
  let sheet=null,timeCol=-1,opsCol=-1;
  const candidates=name?[ss.getSheetByName(name)].filter(Boolean):ss.getSheets();
  for(const sh of candidates){
    if(sh.getLastRow()<1)continue;
    const head=sh.getRange(1,1,1,sh.getLastColumn()).getDisplayValues()[0].map(x=>x.trim().toLowerCase());
    const t=head.findIndex(x=>x.indexOf('timestamp')===0),o=head.findIndex(x=>x.indexOf('ops')===0);
    if(t>=0&&o>=0){sheet=sh;timeCol=t;opsCol=o;break;}
  }
  if(!sheet)throw new Error('Tab Prework dengan kolom Timestamp dan OpsXXX tidak ditemukan.');
  const result={};
  if(sheet.getLastRow()<2)return result;
  // Baca hanya dua kolom yang dipakai agar cepat walau datanya banyak.
  const n=sheet.getLastRow()-1;
  const times=sheet.getRange(2,timeCol+1,n,1).getValues(),ops=sheet.getRange(2,opsCol+1,n,1).getValues();
  times.forEach((r,i)=>{
    const t=parseStamp_(r[0],tz),key=opsKey_(ops[i][0]);
    if(t&&key)(result[key]=result[key]||[]).push(t);
  });
  return result;
}
/**
 * Nilai pengisian seorang karyawan untuk tanggal + shift (perhitungan dalam WITA).
 * Sah: mulai 2 jam sebelum shift sampai sebelum shift mulai. Yang dipakai pengisian sah PALING AKHIR.
 * Bila tidak ada yang sah, ditampilkan pengisian terakhir beserta catatannya.
 */
function checkPrework_(stamps,date,shift){
  const start=CFG.SHIFT_START_HOUR[shift]*60;
  const day=parseDate_(date).getTime();
  let valid=null,other=null;
  stamps.forEach(s=>{
    const a=s.split(/[- :]/).map(Number);
    // menit sejak 00.00 WITA pada tanggal jadwal (detik diabaikan)
    const min=(Date.UTC(a[0],a[1]-1,a[2],a[3],a[4])-day)/60000+CFG.PREWORK_OFFSET_MINUTES;
    if(min<0||min>=start+540)return; // bukan pengisian untuk shift ini
    const item={s:s,min:min},ok=min>=start-CFG.PREWORK_WINDOW_MINUTES&&min<start;
    if(ok){if(!valid||s>valid.s)valid=item;}else if(!other||s>other.s)other=item;
  });
  const pick=valid||other;
  if(!pick)return {stamp:'',done:false,note:'Belum mengisi'};
  const s=pick.s,stamp=s.slice(8,10)+'/'+s.slice(5,7)+'/'+s.slice(0,4)+s.slice(10);
  const diff=start-pick.min;
  if(valid)return {stamp:stamp,done:true,note:duration_(diff)+' sebelum shift'};
  if(diff>0)return {stamp:stamp,done:false,note:'Terlalu awal: '+duration_(diff)+' sebelum shift'};
  return {stamp:stamp,done:false,note:diff===0?'Terlambat: diisi saat shift mulai':'Terlambat: '+duration_(-diff)+' setelah shift mulai'};
}
function duration_(min){
  const h=Math.floor(min/60),m=min%60;
  return [h?h+' Jam':'',m?m+' Menit':''].filter(Boolean).join(' ');
}
/** Simpan alasan karyawan yang belum Prework (terpisah dari Alokasi MP). Alasan kosong = hapus. */
function setPreworkReason_(user,p){
  validatePreworkShift_(p.date,p.shift);
  const id=String(p.employeeId||''),reason=String(p.reason||'');
  if(reason&&!ABSENT_REASONS.includes(reason))throw new Error('Alasan harus Sakit, Cuti, Izin, atau Tanpa Ket.');
  const person=preworkSchedule_(p.date,p.shift).find(x=>x.employeeId===id);
  if(!person)throw new Error('Karyawan tidak ditemukan pada schedule tanggal/shift ini.');
  const lock=LockService.getScriptLock();lock.waitLock(15000);
  try{
    const ss=ops_();
    let sh=ss.getSheetByName('PREWORK_NOTE');
    if(!sh){sh=ss.insertSheet('PREWORK_NOTE');sh.getRange(1,1,1,TABS.PREWORK_NOTE.length).setValues([TABS.PREWORK_NOTE]);sh.setFrozenRows(1);}
    const key=p.date+'|'+p.shift+'|'+id;
    const vals=[key,p.date,String(p.shift),id,person.name,reason,new Date().toISOString(),user.username];
    const keys=sh.getDataRange().getValues().map(r=>r[0]),i=keys.indexOf(key);
    if(i>0)sh.getRange(i+1,1,1,vals.length).setValues([vals]);else sh.appendRow(vals);
    return {ok:true};
  }finally{lock.releaseLock();}
}
/** Jalankan manual dari editor untuk memeriksa akses dan kecepatan baca. Lihat hasilnya di Execution log. */
function testPrework(){
  const date=Utilities.formatDate(new Date(),Session.getScriptTimeZone(),'yyyy-MM-dd');
  let t=Date.now();
  const entries=readPrework_();
  Logger.log('Data Prework: '+Object.keys(entries).length+' karyawan, '+(Date.now()-t)/1000+' detik');
  t=Date.now();
  const schedule=readSchedule_(date,2);
  Logger.log('Jadwal shift 2 '+date+': '+schedule.length+' karyawan, '+(Date.now()-t)/1000+' detik');
  [1,2,3].forEach(n=>{
    const all=readSchedule_(date,n);
    const skipped=all.filter(p=>skipPrework_(p.team));
    Logger.log('Shift '+n+' | tim: '+[...new Set(all.map(p=>p.team||'(kosong)'))].join(', ')+' | tidak wajib Prework: '+(skipped.map(p=>p.name+' ['+p.team+']').join(', ')||'tidak ada'));
  });
  Logger.log('Prework Middle (JK P): '+preworkSchedule_(date,'M').length+' | Prework Shift 2: '+preworkSchedule_(date,'2').length);
}
/** Menerima nilai tanggal Sheets atau teks 'dd/mm/yyyy h:mm:ss'; hasil 'yyyy-MM-dd HH:mm:ss'. */
function parseStamp_(v,tz){
  if(v instanceof Date)return Utilities.formatDate(v,tz,'yyyy-MM-dd HH:mm:ss');
  const m=String(v).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:\s+(\d{1,2})[:.](\d{2})(?:[:.](\d{2}))?)?/);
  if(!m)return '';
  const two=x=>('0'+(x||0)).slice(-2);
  return m[3]+'-'+two(m[2])+'-'+two(m[1])+' '+two(m[4])+':'+two(m[5])+':'+two(m[6]);
}
/** Cocokkan OpsID lewat angkanya saja: 'Ops2080463', 'OPS 2080463', '2080463' dianggap sama. */
function opsKey_(v){return String(v==null?'':v).replace(/\D/g,'');}
function movePerson_(user,p){
  validateDateShift_(p.date,p.shift);
  const id=String(p.employeeId||''),target=String(p.target||'');
  const valid=['UNASSIGNED',...GROUPS,'Istirahat','Tidak Hadir'];
  if(!id||!valid.includes(target))throw new Error('Karyawan atau kelompok tujuan tidak valid.');
  if(target==='Tidak Hadir'&&!ABSENT_REASONS.includes(p.reason))throw new Error('Alasan tidak hadir harus Cuti, Sakit, Izin, atau Tanpa Ket.');
  const lock=LockService.getScriptLock();lock.waitLock(15000);
  try{
    const board=getBoard_(user,p.date,p.shift),person=board.people.find(x=>x.employeeId===id);
    if(!person)throw new Error('Karyawan tidak ditemukan pada schedule tanggal/shift ini.');
    const from=person.currentGroup,now=new Date(),ss=ops_(),key=p.date+'|'+p.shift;
    const att=ss.getSheetByName('ATTENDANCE'),rows=att.getDataRange().getValues();
    let rowIndex=-1;
    for(let i=1;i<rows.length;i++)if(rows[i][0]===key&&String(rows[i][3])===id){rowIndex=i+1;break;}
    let origin=person.originGroup||'';
    let breakStart=person.breakStart||'';
    if(target==='Istirahat'){
      if(from==='UNASSIGNED'||from==='Tidak Hadir'||from==='Istirahat')throw new Error('Karyawan harus berada di kelompok kerja sebelum mulai istirahat.');
      origin=from;breakStart=now.toISOString();
      const log=ss.getSheetByName('BREAK_LOG');log.appendRow([Utilities.getUuid(),p.date,p.shift,id,person.name,origin,now.toISOString(),'','',user.username,'']);
    } else if(from==='Istirahat'){
      const start=new Date(breakStart),duration=Math.max(0,Math.round((now-start)/60000));
      const log=ss.getSheetByName('BREAK_LOG'),lr=log.getLastRow();
      for(let i=lr;i>=2;i--){if(String(log.getRange(i,4).getValue())===id&&!log.getRange(i,8).getValue()){log.getRange(i,8,1,3).setValues([[now.toISOString(),duration,user.username]]);break;}}
      origin='';breakStart='';
    }
    const reason=target==='Tidak Hadir'?p.reason:'';
    const vals=[key,p.date,String(p.shift),id,person.name,person.team,target,reason,origin,breakStart,now.toISOString(),user.username];
    if(rowIndex>0)att.getRange(rowIndex,1,1,vals.length).setValues([vals]);else att.appendRow(vals);
    ss.getSheetByName('ACTIVITY_LOG').appendRow([now.toISOString(),p.date,String(p.shift),user.username,id,person.name,'MOVE',from,target,reason]);
    return getBoard_(user,p.date,p.shift);
  } finally {lock.releaseLock();}
}
function ops_(){
  const props=PropertiesService.getScriptProperties(),id=props.getProperty('OPS_SPREADSHEET_ID')||CFG.OPS_SPREADSHEET_ID;
  if(!id)throw new Error('Database operasional belum dibuat. Jalankan setupDatabase().');
  return SpreadsheetApp.openById(id);
}
function readObjects_(sh){
  if(!sh||sh.getLastRow()<2)return [];
  const v=sh.getDataRange().getValues(),h=v[0];
  // Sheets mengubah teks 'yyyy-MM-dd' menjadi tipe tanggal; kembalikan ke teks agar filter tanggal cocok.
  const tz=sh.getParent().getSpreadsheetTimeZone();
  return v.slice(1).filter(r=>r.some(x=>x!==''&&x!==null)).map(r=>{const o={};h.forEach((k,i)=>{const x=r[i];o[k]=x instanceof Date?(k==='date'?Utilities.formatDate(x,tz,'yyyy-MM-dd'):x.toISOString()):x;});return o;});
}
function validateDateShift_(date,shift){if(!/^\d{4}-\d{2}-\d{2}$/.test(String(date)))throw new Error('Format tanggal tidak valid.');if(!['1','2','3'].includes(String(shift)))throw new Error('Shift harus 1, 2, atau 3.');}
function validatePreworkShift_(date,shift){validateDateShift_(date,String(shift)==='M'?'2':shift);}
function parseDate_(s){const a=String(s).split('-').map(Number);return new Date(Date.UTC(a[0],a[1]-1,a[2]));}
function sha256_(s){return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,String(s),Utilities.Charset.UTF_8).map(b=>(b<0?b+256:b).toString(16).padStart(2,'0')).join('');}
/** Owner helper: run after setting SOURCE_SPREADSHEET_ID, OPS_SPREADSHEET_ID (optional),
 * SCHEDULE_START_DATE, ADMIN_USERNAME and ADMIN_PIN in Project Settings > Script Properties.
 */
function showConfiguration(){Logger.log(JSON.stringify({
  SOURCE_SPREADSHEET_ID:PropertiesService.getScriptProperties().getProperty('SOURCE_SPREADSHEET_ID')||CFG.SOURCE_SPREADSHEET_ID,
  SOURCE_SHEET_NAME:PropertiesService.getScriptProperties().getProperty('SOURCE_SHEET_NAME')||CFG.SOURCE_SHEET_NAME,
  SCHEDULE_START_DATE:PropertiesService.getScriptProperties().getProperty('SCHEDULE_START_DATE')||CFG.SCHEDULE_START_DATE,
  OPS_SPREADSHEET_ID:PropertiesService.getScriptProperties().getProperty('OPS_SPREADSHEET_ID')||'(will be created)'
},null,2));}

function makePinHash(pin){if(!pin)throw new Error('Masukkan PIN.');Logger.log(sha256_(pin));}

/** Owner-only maintenance helper. Run manually in Apps Script editor.
 * Example: addUser('pic.shift1','PIN_KUAT','PIC')
 * Roles: OWNER, SPV, PIC. Never share PIN in chat or commit it to GitHub.
 */
function addUser(username,pin,role){
  if(!username||!pin||!role)throw new Error('Username, PIN, dan role wajib diisi.');
  role=String(role).toUpperCase();
  if(!['OWNER','SPV','PIC'].includes(role))throw new Error('Role harus OWNER, SPV, atau PIC.');
  const sh=ops_().getSheetByName('USERS');
  const data=sh.getDataRange().getValues();
  if(data.slice(1).some(r=>String(r[0]).toLowerCase()===String(username).toLowerCase()))throw new Error('Username sudah ada.');
  sh.appendRow([username,sha256_(pin),role,true]);
  Logger.log('User dibuat: '+username+' ('+role+').');
}
