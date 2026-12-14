/** InnovEd Portal backend — Google Apps Script. Deploy: Deploy > Web app > Execute as ME, access ANYONE.
 *  SETUP: 1) EDIT HERE: sheet + folder IDs  2) Project Settings > Script properties: ADMIN_KEY = <long secret>
 *  Sheets are auto-created with headers on first request. */
const CFG = { SHEET_ID: 'PASTE_SHEET_ID', FOLDER_ID: 'PASTE_DRIVE_FOLDER_ID', MAX_FILE_MB: 4 }; // <-- EDIT HERE
const TERMS_VERSION = '14-12-2026'; // matches terms.html "Last Updated"
const H = {
  School_Registrations: ['RegID','Created','Status','Name','Category','Board','Email','Phone','Students','Address','TermsVersion','ConsentAt','DupKey','Updated'],
  School_Representatives: ['RegID','Created','RepName','Designation','RepEmail','Mobile','Age','Experience','Consent'],
  Partnership_Interests: ['RegID','Expect','Contact'],
  Admin_Activity_Log: ['Time','RegID','Action','From','To','Note']
};
const STATUSES = ['PENDING REVIEW','Under Review','Additional Information Required','Verified','Approved','Rejected'];
const OK_MIME = ['application/pdf','image/png','image/jpeg'];

function sh_(n){ const ss=SpreadsheetApp.openById(CFG.SHEET_ID); let s=ss.getSheetByName(n);
  if(!s){ s=ss.insertSheet(n); s.appendRow(H[n]); s.setFrozenRows(1); } return s; }
function rows_(n){ const v=sh_(n).getDataRange().getValues(); const h=v.shift(); return v.map(r=>Object.fromEntries(h.map((k,i)=>[k,r[i]]))); }
function add_(n,o){ sh_(n).appendRow(H[n].map(k=>o[k]===undefined?'':o[k])); }
function out_(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet(){ return out_({ok:true,service:'InnovEd'}); }

function doPost(e){
  const lock=LockService.getScriptLock(); lock.waitLock(20000);
  try{ const q=JSON.parse(e.postData.contents);
    if(q.action==='submit') return out_(submit_(q.data));
    const key=PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
    if(!key||q.key!==key){ Utilities.sleep(1500); return out_({ok:false,error:'Unauthorised'}); }
    if(q.action==='list') return out_({ok:true,schools:rows_('School_Registrations'),reps:rows_('School_Representatives'),
      interests:rows_('Partnership_Interests')});
    if(q.action==='status') return out_(setStatus_(q));
    return out_({ok:false,error:'Unknown action'});
  }catch(err){ return out_({ok:false,error:String(err)}); } finally{ lock.releaseLock(); }
}

function submit_(d){
  ['Name','Category','Board','Email','Phone','RepName','Designation','RepEmail','Mobile'].forEach(k=>{ if(!String(d[k]||'').trim()) throw new Error('Missing '+k); });
  if(!d.Consent) throw new Error('Consent required');
  const now=new Date(), dupKey=(d.Name+'|'+d.Email).toLowerCase().replace(/[^a-z0-9|@.]/g,'');
  // Duplicate protection: same school name + official email => attach as extra representative
  const found=rows_('School_Registrations').find(r=>r.DupKey===dupKey);
  const id=found?found.RegID:'INV-'+now.getFullYear()+'-'+Utilities.getUuid().slice(0,6).toUpperCase();
  add_('School_Representatives',Object.assign({},d,{RegID:id,Created:now,Consent:'Yes'}));
  if(!found){
    add_('School_Registrations',Object.assign({},d,{RegID:id,Created:now,Updated:now,Status:STATUSES[0],DupKey:dupKey,TermsVersion:TERMS_VERSION,ConsentAt:now}));
    add_('Partnership_Interests',Object.assign({},d,{RegID:id}));
    add_('Admin_Activity_Log',{Time:now,RegID:id,Action:'Registered',To:STATUSES[0]});
  } else add_('Admin_Activity_Log',{Time:now,RegID:id,Action:'Representative added (duplicate prevented)',Note:d.RepEmail});
  return {ok:true,regId:id,duplicate:!!found};
}

function setStatus_(q){
  if(STATUSES.indexOf(q.status)<0) throw new Error('Bad status');
  const s=sh_('School_Registrations'), v=s.getDataRange().getValues(), h=v[0], ci=h.indexOf('RegID');
  for(let i=1;i<v.length;i++) if(v[i][ci]===q.regId){
    const old=v[i][h.indexOf('Status')];
    s.getRange(i+1,h.indexOf('Status')+1).setValue(q.status); s.getRange(i+1,h.indexOf('Updated')+1).setValue(new Date());
    add_('Admin_Activity_Log',{Time:new Date(),RegID:q.regId,Action:'Status change',From:old,To:q.status,Note:q.note||''}); return {ok:true};
  } throw new Error('Not found');
}
