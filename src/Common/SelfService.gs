/** Production candidate. Additive self-service; disabled until explicit release approval. */
const SS_CFG=Object.freeze({sheetId:'1AxxlWJ0EWh8_mNxdg2eBxeXl5k8gzY_wkb6lRYZl4So',timezone:'Asia/Bangkok'});
function ss_fail_(code, message) { const e = new Error(message); e.code = code; throw e; }
function ss_db_() {
  const db=SpreadsheetApp.openById(SS_CFG.sheetId);
  if(db.getSpreadsheetTimeZone()!==SS_CFG.timezone) ss_fail_('TIMEZONE','เขตเวลาฐานข้อมูลไม่ถูกต้อง');
  return db;
}
function ss_table_(db, name, required) {
  const sheet = db.getSheetByName(name);
  if (!sheet) ss_fail_('SCHEMA', 'ไม่พบตาราง ' + name);
  const values = sheet.getDataRange().getValues(), headers = values[0], map = {};
  headers.forEach((x,i) => { const k=String(x).trim(); if(k) { if(k in map) ss_fail_('SCHEMA','ชื่อคอลัมน์ซ้ำ'); map[k]=i; } });
  required.forEach(k => { if (!(k in map)) ss_fail_('SCHEMA', 'ไม่พบคอลัมน์ ' + k); });
  return {sheet, values, map};
}
function ss_hash_(text) { return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,text).map(x=>('0'+((x+256)%256).toString(16)).slice(-2)).join(''); }
function ss_verifyLine_(token) {
  const channel = PropertiesService.getScriptProperties().getProperty('LINE_LOGIN_CHANNEL_ID');
  if (!channel) ss_fail_('CONFIG', 'ยังไม่ได้ยืนยัน LINE Login Channel ID');
  if (typeof token !== 'string' || token.length < 20 || token.length > 10000) ss_fail_('AUTH','กรุณาเข้าสู่ LINE ใหม่');
  const r = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', {
    method:'post', payload:{id_token:token, client_id:channel}, muteHttpExceptions:true
  });
  if (r.getResponseCode() !== 200) ss_fail_('AUTH','LINE token ไม่ผ่านการตรวจสอบ');
  const p = JSON.parse(r.getContentText());
  if (p.iss !== 'https://access.line.me' || String(p.aud) !== channel || !Number.isFinite(p.exp) || p.exp*1000 <= Date.now() || !/^U[a-f0-9]{32}$/.test(p.sub || '')) ss_fail_('AUTH','ข้อมูลยืนยัน LINE ไม่ถูกต้อง');
  return p.sub;
}
function ss_limited_(uid) {
  const cache=CacheService.getScriptCache(), key='rate:'+ss_hash_(uid), n=Number(cache.get(key)||0)+1;
  cache.put(key,String(n),60);
  if(n>15) ss_fail_('RATE_LIMIT','ลองใหม่ในอีกหนึ่งนาที');
}

function ss_selfApi_(p) {
 let lock;
 try {
  if(PropertiesService.getScriptProperties().getProperty('SELF_SERVICE_ENABLED')!=='true') ss_fail_('DISABLED','ประวัติและคำขอลายังไม่เปิดใช้งาน');
  if(!p||!['selfProfile','history','leaveList','leaveRequest','adminAttendance','adminLeaves','adminDecide'].includes(p.action)) ss_fail_('ACTION','คำสั่งไม่ถูกต้อง');
  const uid=ss_verifyLine_(p.idToken);
  lock=LockService.getScriptLock();if(!lock.tryLock(15000))ss_fail_('BUSY','ระบบกำลังทำงาน กรุณาลองใหม่');
  ss_limited_(uid);
  const db=ss_db_(),t=ss_table_(db,'Employees',['Employee ID','ชื่อพนักงาน','LINE User ID']);
  const rows=t.values.slice(1).filter(r=>String(r[t.map['LINE User ID']]).trim()===uid);
  if(rows.length>1)ss_fail_('DUPLICATE_BINDING','พบการผูกบัญชีซ้ำ กรุณาติดต่อผู้ดูแล');
  if(rows.length!==1)ss_fail_('NOT_REGISTERED','ยังไม่ได้ผูกบัญชี กรุณาติดต่อผู้ดูแล');
  const emp={id:String(rows[0][t.map['Employee ID']]).trim(),name:String(rows[0][t.map['ชื่อพนักงาน']])};
  if(!emp.id||emp.id.startsWith('UAT_')||t.values.slice(1).filter(r=>String(r[t.map['Employee ID']]).trim()===emp.id).length!==1)ss_fail_('EMPLOYEE','ข้อมูลพนักงานไม่ถูกต้อง');
  if(p.action==='selfProfile')return {ok:true,canAdmin:ss_isAdmin_(emp),employeeId:emp.id,employeeName:emp.name};
  if(['adminAttendance','adminLeaves','adminDecide'].includes(p.action))return ss_adminApi_(db,emp,p);
  if(p.action==='history')return ss_history_(db,emp,p);
  if(p.action==='leaveList')return ss_leaveList_(db,emp);
  return ss_leaveRequest_(db,emp,p);
 }catch(e){return {ok:false,code:e.code||'SERVER',message:e.code?e.message:'ยังยืนยันผลไม่ได้ กรุณาตรวจคำขอเดิม'};}
 finally{if(lock&&lock.hasLock())lock.releaseLock();}
}
function ss_selfResponse_(p) {
 return ContentService.createTextOutput(JSON.stringify(ss_selfApi_(p))).setMimeType(ContentService.MimeType.JSON);
}
// All callers must use api(): verified LINE identity + employee mapping + script lock.
function ss_dateOnly_(value) {
  if(value instanceof Date && Number.isFinite(value.getTime())) return Utilities.formatDate(value,SS_CFG.timezone,'yyyy-MM-dd');
  if(typeof value==='string' && /^\d{4}-\d{2}-\d{2}$/.test(value)) {
    const d=new Date(value+'T00:00:00Z');
    if(Number.isFinite(d.getTime()) && d.toISOString().slice(0,10)===value) return value;
  }
  return '';
}
function ss_displayTime_(value) {
  if(value instanceof Date && Number.isFinite(value.getTime())) return Utilities.formatDate(new Date(Math.round(value.getTime()/1000)*1000),SS_CFG.timezone,'HH:mm:ss');
  return typeof value==='string' && /^\d{1,2}:\d{2}(:\d{2})?$/.test(value.trim())?value.trim():'';
}
function ss_history_(db,emp,p) {
  if(typeof p.month!=='string'||!/^\d{4}-(0[1-9]|1[0-2])$/.test(p.month)) ss_fail_('MONTH','กรุณาเลือกเดือน');
  const offset=p.offset===undefined?0:p.offset;
  if(!Number.isInteger(offset)||offset<0||offset>100000) ss_fail_('PAGE','หน้าที่ขอไม่ถูกต้อง');
  const t=ss_table_(db,'Attendance',['Employee ID','วันที่','เวลาเช็กอิน','เวลาเช็กเอาต์','สถานที่','ชั่วโมงทำงาน','สถานะ']);
  const m=t.map, rows=t.values.slice(1).filter(r=>String(r[m['Employee ID']])===emp.id)
    .map((r,i)=>({r,i,date:ss_dateOnly_(r[m['วันที่']])||ss_dateOnly_(r[m['เวลาเช็กอิน']])}))
    .filter(x=>x.date.slice(0,7)===p.month).sort((a,b)=>b.date.localeCompare(a.date)||b.i-a.i);
  const items=rows.slice(offset,offset+50).map(({r,date})=>({date,clockIn:ss_displayTime_(r[m['เวลาเช็กอิน']]),clockOut:ss_displayTime_(r[m['เวลาเช็กเอาต์']]),location:String(r[m['สถานที่']]||''),hours:ss_hours_(r[m['ชั่วโมงทำงาน']],r[m['เวลาเช็กอิน']],r[m['เวลาเช็กเอาต์']]),status:String(r[m['สถานะ']]||'')}));
  return {ok:true,employeeId:emp.id,employeeName:emp.name,month:p.month,items,total:rows.length,nextOffset:offset+50<rows.length?offset+50:null};
}
const SS_LEAVE_HEADERS_=['Request ID','วันที่ส่งคำขอ','Employee ID','ชื่อพนักงาน','ประเภทการลา','วันเริ่มลา','วันสิ้นสุด','จำนวนวัน / ช่วงเวลา','เหตุผล','ไฟล์แนบ','สถานะอนุมัติ','ผู้อนุมัติ','หมายเหตุ','Leave ID','วันที่เริ่มลา','วันที่สิ้นสุด','จำนวนวัน','สถานะ','หมายเหตุผู้อนุมัติ','วันที่ยื่น','วันที่ดำเนินการ'];
function ss_leaveStatus_(r,m) {
  const a=String(r[m['สถานะอนุมัติ']]||''),b=String(r[m['สถานะ']]||'');
  if(a && b && a!==b) return 'ข้อมูลสถานะไม่ตรงกัน ติดต่อผู้ดูแล';
  return a||b||'รอตรวจสอบ';
}
function ss_leaveItem_(r,m) {
  return {requestId:String(r[m['Request ID']]||r[m['Leave ID']]||''),type:String(r[m['ประเภทการลา']]||''),startDate:ss_dateOnly_(r[m['วันเริ่มลา']])||ss_dateOnly_(r[m['วันที่เริ่มลา']]),endDate:ss_dateOnly_(r[m['วันสิ้นสุด']])||ss_dateOnly_(r[m['วันที่สิ้นสุด']]),days:r[m['จำนวนวัน']]||r[m['จำนวนวัน / ช่วงเวลา']]||'',reason:String(r[m['เหตุผล']]||''),status:ss_leaveStatus_(r,m),reviewNote:String(r[m['หมายเหตุผู้อนุมัติ']]||'')};
}
function ss_leaveList_(db,emp) {
  const t=ss_table_(db,'Leave',SS_LEAVE_HEADERS_);
  const rows=t.values.slice(1).filter(r=>String(r[t.map['Employee ID']])===emp.id).reverse();
  return {ok:true,items:rows.slice(0,100).map(r=>ss_leaveItem_(r,t.map)),total:rows.length};
}
function ss_leaveRequest_(db,emp,p) {
  if(typeof p.requestId!=='string'||!/^lv_[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/.test(p.requestId)) ss_fail_('REQUEST','รหัสคำขอไม่ถูกต้อง');
  const t=ss_table_(db,'Leave',SS_LEAVE_HEADERS_),m=t.map;
  const existing=t.values.slice(1).find(r=>r[m['Request ID']]===p.requestId);
  if(existing) {
    if(String(existing[m['Employee ID']])!==emp.id) ss_fail_('REQUEST','รหัสคำขอใช้ไม่ได้');
    if(existing[m['ประเภทการลา']]!==p.leaveType || ss_dateOnly_(existing[m['วันเริ่มลา']])!==p.startDate || ss_dateOnly_(existing[m['วันสิ้นสุด']])!==p.endDate || existing[m['เหตุผล']]!==String(p.reason||'').trim()) ss_fail_('REQUEST','รายละเอียดไม่ตรงกับคำขอเดิม');
    return {ok:true,recorded:true,item:ss_leaveItem_(existing,m)};
  }
  if(!['ลาป่วย','ลากิจ','ลาพักร้อน'].includes(p.leaveType)) ss_fail_('LEAVE_TYPE','เลือกประเภทการลา');
  const start=ss_dateOnly_(p.startDate),end=ss_dateOnly_(p.endDate);
  if(!start||!end||start>end||start<'2020-01-01'||end>'2100-12-31') ss_fail_('DATES','วันที่ลาไม่ถูกต้อง');
  const days=(Date.parse(end+'T00:00:00Z')-Date.parse(start+'T00:00:00Z'))/86400000+1;
  if(days>366) ss_fail_('DATES','คำขอหนึ่งรายการต้องไม่เกิน 366 วัน');
  if(typeof p.reason!=='string'||!p.reason.trim()||p.reason.trim().length>1000) ss_fail_('REASON','ระบุเหตุผลไม่เกิน 1,000 ตัวอักษร');
  const overlap=t.values.slice(1).some(r=>{
    if(String(r[m['Employee ID']])!==emp.id) return false;
    const status=ss_leaveStatus_(r,m),a=ss_dateOnly_(r[m['วันเริ่มลา']])||ss_dateOnly_(r[m['วันที่เริ่มลา']]),b=ss_dateOnly_(r[m['วันสิ้นสุด']])||ss_dateOnly_(r[m['วันที่สิ้นสุด']]);
    return !['ไม่อนุมัติ','ปฏิเสธ','ยกเลิก'].includes(status)&&a&&b&&a<=end&&b>=start;
  });
  if(overlap) ss_fail_('OVERLAP','มีคำขอลาในช่วงนี้แล้ว กรุณาตรวจรายการเดิม');
  const now=new Date(),data={'Request ID':p.requestId,'Leave ID':Utilities.getUuid(),'วันที่ส่งคำขอ':now,'วันที่ยื่น':now,'Employee ID':emp.id,'ชื่อพนักงาน':emp.name,'ประเภทการลา':p.leaveType,'วันเริ่มลา':start,'วันที่เริ่มลา':start,'วันสิ้นสุด':end,'วันที่สิ้นสุด':end,'จำนวนวัน / ช่วงเวลา':days,'จำนวนวัน':days,'เหตุผล':p.reason.trim(),'สถานะอนุมัติ':'รออนุมัติ','สถานะ':'รออนุมัติ','หมายเหตุ':'เต็มวัน · จำนวนวันตามปฏิทิน ยังไม่หักสิทธิ์วันลา'};
  const row=t.sheet.getLastRow()+1;
  const requests=Object.keys(data).map(k=>{
    const v=data[k],cell={userEnteredValue:v instanceof Date?{numberValue:v.getTime()/86400000+25569+7/24}:typeof v==='number'?{numberValue:v}:{stringValue:String(v)}};
    if(v instanceof Date) cell.userEnteredFormat={numberFormat:{type:'DATE_TIME',pattern:'dd/MM/yyyy HH:mm:ss'}};
    return {updateCells:{range:{sheetId:t.sheet.getSheetId(),startRowIndex:row-1,endRowIndex:row,startColumnIndex:m[k],endColumnIndex:m[k]+1},rows:[{values:[cell]}],fields:v instanceof Date?'userEnteredValue,userEnteredFormat.numberFormat':'userEnteredValue'}};
  });
  if(row>t.sheet.getMaxRows()) requests.unshift({appendDimension:{sheetId:t.sheet.getSheetId(),dimension:'ROWS',length:row-t.sheet.getMaxRows()}});
  const response=UrlFetchApp.fetch('https://sheets.googleapis.com/v4/spreadsheets/'+SS_CFG.sheetId+':batchUpdate',{method:'post',contentType:'application/json',headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()},payload:JSON.stringify({requests}),muteHttpExceptions:true});
  if(response.getResponseCode()!==200) ss_fail_('WRITE_UNCERTAIN','ยังยืนยันคำขอไม่ได้ กรุณาส่งคำขอเดิมอีกครั้ง');
  SpreadsheetApp.flush();
  const check=ss_table_(db,'Leave',SS_LEAVE_HEADERS_),saved=check.values.find(r=>r[check.map['Request ID']]===p.requestId&&r[check.map['Employee ID']]===emp.id);
  if(!saved||!saved[check.map['Leave ID']]) ss_fail_('WRITE_UNCERTAIN','ยังยืนยันคำขอไม่ได้ กรุณาส่งคำขอเดิมอีกครั้ง');
  return {ok:true,recorded:true,item:ss_leaveItem_(saved,check.map)};
}

function ss_hours_(stored,start,end) {
 if(typeof stored==='number'&&Number.isFinite(stored)&&stored>=0)return stored;
 if(start instanceof Date&&end instanceof Date&&Number.isFinite(start.getTime())&&Number.isFinite(end.getTime())&&start.getFullYear()>=2000&&end>=start)return Math.round((end-start)/3600000*100)/100;
 return null;
}

// Called only after verified token -> unique Employees mapping and the API script lock.
const SS_ADMIN_IDS_=Object.freeze(['ADMIN001']);
const SS_AUDIT_HEADERS_=['Decision ID','Leave ID','Employee ID','Actor Employee ID','Action','Note','Previous Status','New Status','Expected Revision','Recorded At'];
function ss_isAdmin_(emp) {return SS_ADMIN_IDS_.includes(emp.id);}
function ss_requireAdmin_(emp) {if(!ss_isAdmin_(emp))ss_fail_('FORBIDDEN','ไม่มีสิทธิ์ผู้ดูแล');}
function ss_leaveKey_(r,m) {return String(r[m['Leave ID']]||r[m['Request ID']]||'');}
function ss_revision_(r,m) {
  return ss_hash_(JSON.stringify(SS_LEAVE_HEADERS_.map(k=>r[m[k]] instanceof Date?r[m[k]].toISOString():r[m[k]]===undefined?'':r[m[k]])));
}
function ss_adminLeaveItem_(r,m) {
  return Object.assign(ss_leaveItem_(r,m),{leaveId:ss_leaveKey_(r,m),employeeId:String(r[m['Employee ID']]||''),employeeName:String(r[m['ชื่อพนักงาน']]||''),revision:ss_revision_(r,m),canDecide:r[m['สถานะอนุมัติ']]==='รออนุมัติ'&&r[m['สถานะ']]==='รออนุมัติ',actor:String(r[m['ผู้อนุมัติ']]||''),decidedAt:r[m['วันที่ดำเนินการ']] instanceof Date?Utilities.formatDate(r[m['วันที่ดำเนินการ']],SS_CFG.timezone,'dd/MM/yyyy HH:mm:ss'):String(r[m['วันที่ดำเนินการ']]||'')});
}
function ss_adminApi_(db,emp,p) {
  ss_requireAdmin_(emp);
  if(PropertiesService.getScriptProperties().getProperty('ADMIN_SERVICE_ENABLED')!=='true')ss_fail_('ADMIN_DISABLED','หน้าแอดมินยังไม่เปิดใช้งาน');
  if(p.action==='adminAttendance')return ss_adminAttendance_(db,p);
  if(p.action==='adminLeaves')return ss_adminLeaves_(db,p,emp);
  if(p.action==='adminDecide')return ss_adminDecide_(db,emp,p);
  ss_fail_('ACTION','คำสั่งผู้ดูแลไม่ถูกต้อง');
}
function ss_pageOffset_(p) {const n=p.offset===undefined?0:p.offset;if(!Number.isInteger(n)||n<0||n>100000)ss_fail_('PAGE','หน้าที่ขอไม่ถูกต้อง');return n;}
function ss_adminAttendance_(db,p) {
  const start=ss_dateOnly_(p.startDate),end=ss_dateOnly_(p.endDate),offset=ss_pageOffset_(p);
  if(!start||!end||start>end||(Date.parse(end)-Date.parse(start))/86400000>366)ss_fail_('DATES','เลือกช่วงวันที่ไม่เกิน 367 วัน');
  if(p.employeeId!==undefined&&typeof p.employeeId!=='string')ss_fail_('EMPLOYEE','ตัวกรองพนักงานไม่ถูกต้อง');
  const e=ss_table_(db,'Employees',['Employee ID','ชื่อพนักงาน']);
  const employees=e.values.slice(1).filter(r=>r[e.map['Employee ID']]).map(r=>({id:String(r[e.map['Employee ID']]),name:String(r[e.map['ชื่อพนักงาน']])}));
  const t=ss_table_(db,'Attendance',['Employee ID','ชื่อพนักงาน','วันที่','เวลาเช็กอิน','เวลาเช็กเอาต์','สถานที่','ชั่วโมงทำงาน','สถานะ']),m=t.map;
  const rows=t.values.slice(1).map((r,i)=>({r,i,date:ss_dateOnly_(r[m['วันที่']])||ss_dateOnly_(r[m['เวลาเช็กอิน']])})).filter(x=>x.date>=start&&x.date<=end&&(!p.employeeId||String(x.r[m['Employee ID']])===p.employeeId));
  const openCount=rows.filter(x=>x.r[m['เวลาเช็กอิน']]&&!x.r[m['เวลาเช็กเอาต์']]).length;
  const filtered=rows.filter(x=>!p.openOnly||(x.r[m['เวลาเช็กอิน']]&&!x.r[m['เวลาเช็กเอาต์']])).sort((a,b)=>b.date.localeCompare(a.date)||b.i-a.i);
  const items=filtered.slice(offset,offset+50).map(({r,date})=>({employeeId:String(r[m['Employee ID']]),employeeName:String(r[m['ชื่อพนักงาน']]||''),date,clockIn:ss_displayTime_(r[m['เวลาเช็กอิน']]),clockOut:ss_displayTime_(r[m['เวลาเช็กเอาต์']]),location:String(r[m['สถานที่']]||''),hours:typeof r[m['ชั่วโมงทำงาน']]==='number'&&Number.isFinite(r[m['ชั่วโมงทำงาน']])?r[m['ชั่วโมงทำงาน']]:null,status:String(r[m['สถานะ']]||''),open:Boolean(r[m['เวลาเช็กอิน']]&&!r[m['เวลาเช็กเอาต์']])}));
  return {ok:true,employees,items,total:filtered.length,openCount,nextOffset:offset+50<filtered.length?offset+50:null};
}
function ss_adminLeaves_(db,p,emp) {
  const offset=ss_pageOffset_(p),filter=p.status||'pending';
  if(!['pending','history','all'].includes(filter))ss_fail_('STATUS','ตัวกรองสถานะไม่ถูกต้อง');
  const t=ss_table_(db,'Leave',SS_LEAVE_HEADERS_),m=t.map;
  const rows=t.values.slice(1).filter(r=>r[m['Employee ID']]&&(!p.employeeId||String(r[m['Employee ID']])===p.employeeId)).map(r=>ss_adminLeaveItem_(r,m));
  // Conflicted legacy records stay visible for review, but have no decision buttons.
  rows.forEach(x=>{if(x.employeeId===emp.id){x.canDecide=false;x.blockedReason='ไม่สามารถอนุมัติคำขอของตนเอง';}});
  const filtered=rows.filter(x=>filter==='all'||(filter==='pending'?(x.status==='รออนุมัติ'||x.status.includes('ไม่ตรงกัน')):x.status!=='รออนุมัติ')).reverse();
  return {ok:true,items:filtered.slice(offset,offset+50),total:filtered.length,nextOffset:offset+50<filtered.length?offset+50:null};
}
function ss_decisionCells_(table,row,data) {
  return Object.keys(data).map(k=>{
    const v=data[k],cell={userEnteredValue:v instanceof Date?{numberValue:v.getTime()/86400000+25569+7/24}:typeof v==='number'?{numberValue:v}:{stringValue:String(v)}};
    if(v instanceof Date)cell.userEnteredFormat={numberFormat:{type:'DATE_TIME',pattern:'dd/MM/yyyy HH:mm:ss'}};
    return {updateCells:{range:{sheetId:table.sheet.getSheetId(),startRowIndex:row-1,endRowIndex:row,startColumnIndex:table.map[k],endColumnIndex:table.map[k]+1},rows:[{values:[cell]}],fields:v instanceof Date?'userEnteredValue,userEnteredFormat.numberFormat':'userEnteredValue'}};
  });
}
function ss_adminDecide_(db,emp,p) {
  ss_requireAdmin_(emp);
  if(typeof p.decisionId!=='string'||!/^ad_[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/.test(p.decisionId)||typeof p.leaveId!=='string'||!p.leaveId||p.leaveId.length>100)ss_fail_('REQUEST','รหัสรายการไม่ถูกต้อง');
  if(!['approve','reject'].includes(p.decision)||typeof p.note!=='string'||!p.note.trim()||p.note.trim().length>1000)ss_fail_('DECISION','เลือกผลและระบุหมายเหตุไม่เกิน 1,000 ตัวอักษร');
  if(p.expectedStatus!=='รออนุมัติ'||typeof p.expectedRevision!=='string'||!/^[a-f0-9]{64}$/.test(p.expectedRevision))ss_fail_('REVISION','กรุณาเปิดข้อมูลล่าสุดก่อนดำเนินการ');
  const t=ss_table_(db,'Leave',SS_LEAVE_HEADERS_),m=t.map,a=ss_table_(db,'LeaveAudit',SS_AUDIT_HEADERS_),am=a.map;
  const targets=t.values.slice(1).map((r,i)=>({r,n:i+2})).filter(x=>ss_leaveKey_(x.r,m)===p.leaveId);
  if(targets.length!==1)ss_fail_('LEAVE_ID','ไม่พบคำขอที่มีรหัสไม่ซ้ำ');
  const target=targets[0];
  if(String(target.r[m['Employee ID']])===emp.id)ss_fail_('SELF_APPROVAL','ไม่สามารถอนุมัติหรือปฏิเสธคำขอของตนเอง');
  const status=p.decision==='approve'?'อนุมัติ':'ไม่อนุมัติ',note=p.note.trim();
  const audits=a.values.slice(1).filter(r=>r[am['Decision ID']]===p.decisionId);
  if(audits.length>1)ss_fail_('AUDIT_CONFLICT','พบหลักฐานซ้ำ กรุณาตรวจสอบ');
  if(audits.length===1) {
    const r=audits[0];
    if(r[am['Leave ID']]!==p.leaveId||r[am['Actor Employee ID']]!==emp.id||r[am.Action]!==p.decision||r[am.Note]!==note||r[am['Expected Revision']]!==p.expectedRevision)ss_fail_('REQUEST','รหัสตัดสินใจนี้ถูกใช้กับข้อมูลอื่นแล้ว');
    if(target.r[m['สถานะอนุมัติ']]!==status||target.r[m['สถานะ']]!==status||target.r[m['หมายเหตุผู้อนุมัติ']]!==note||target.r[m['ผู้อนุมัติ']]!==emp.id+' · '+emp.name||r[am['Employee ID']]!==String(target.r[m['Employee ID']])||r[am['New Status']]!==status||!(r[am['Recorded At']] instanceof Date)||!(target.r[m['วันที่ดำเนินการ']] instanceof Date))ss_fail_('WRITE_UNCERTAIN','หลักฐานกับสถานะปัจจุบันไม่ตรงกัน กรุณาตรวจสอบ');
    return {ok:true,recorded:true,decisionId:p.decisionId,item:ss_adminLeaveItem_(target.r,m),replayed:true};
  }
  if(target.r[m['สถานะอนุมัติ']]!==target.r[m['สถานะ']])ss_fail_('STATUS_CONFLICT','สถานะเก่าไม่ตรงกัน ต้องตรวจสอบก่อน ห้ามอนุมัติทับ');
  if(target.r[m['สถานะ']]!=='รออนุมัติ')ss_fail_('ALREADY_DECIDED','คำขอนี้มีผลแล้ว กรุณาเปิดข้อมูลล่าสุด');
  if(ss_revision_(target.r,m)!==p.expectedRevision)ss_fail_('STALE','ข้อมูลเปลี่ยนแล้ว กรุณาเปิดข้อมูลล่าสุด');
  const now=new Date(),auditRow=a.sheet.getLastRow()+1;
  const updates={'สถานะอนุมัติ':status,'สถานะ':status,'ผู้อนุมัติ':emp.id+' · '+emp.name,'หมายเหตุผู้อนุมัติ':note,'วันที่ดำเนินการ':now};
  const audit={'Decision ID':p.decisionId,'Leave ID':p.leaveId,'Employee ID':String(target.r[m['Employee ID']]),'Actor Employee ID':emp.id,'Action':p.decision,'Note':note,'Previous Status':'รออนุมัติ','New Status':status,'Expected Revision':p.expectedRevision,'Recorded At':now};
  const requests=ss_decisionCells_(t,target.n,updates).concat(ss_decisionCells_(a,auditRow,audit));
  if(auditRow>a.sheet.getMaxRows())requests.unshift({appendDimension:{sheetId:a.sheet.getSheetId(),dimension:'ROWS',length:auditRow-a.sheet.getMaxRows()}});
  const response=UrlFetchApp.fetch('https://sheets.googleapis.com/v4/spreadsheets/'+SS_CFG.sheetId+':batchUpdate',{method:'post',contentType:'application/json',headers:{Authorization:'Bearer '+ScriptApp.getOAuthToken()},payload:JSON.stringify({requests}),muteHttpExceptions:true});
  if(response.getResponseCode()!==200)ss_fail_('WRITE_UNCERTAIN','ยังยืนยันผลไม่ได้ กรุณาตรวจด้วยคำสั่งเดิม');
  SpreadsheetApp.flush();
  const fresh=ss_table_(db,'Leave',SS_LEAVE_HEADERS_),freshAudit=ss_table_(db,'LeaveAudit',SS_AUDIT_HEADERS_);
  const saved=fresh.values.slice(1).filter(r=>ss_leaveKey_(r,fresh.map)===p.leaveId),logs=freshAudit.values.slice(1).filter(r=>r[freshAudit.map['Decision ID']]===p.decisionId);
  if(saved.length!==1||logs.length!==1||saved[0][fresh.map['สถานะอนุมัติ']]!==status||saved[0][fresh.map['สถานะ']]!==status||saved[0][fresh.map['หมายเหตุผู้อนุมัติ']]!==note||Object.keys(audit).some(k=>k==='Recorded At'?!(logs[0][freshAudit.map[k]] instanceof Date):logs[0][freshAudit.map[k]]!==audit[k])||saved[0][fresh.map['ผู้อนุมัติ']]!==updates['ผู้อนุมัติ']||!(saved[0][fresh.map['วันที่ดำเนินการ']] instanceof Date))ss_fail_('WRITE_UNCERTAIN','ยังยืนยันสถานะและหลักฐานไม่ครบ กรุณาตรวจด้วยคำสั่งเดิม');
  return {ok:true,recorded:true,decisionId:p.decisionId,item:ss_adminLeaveItem_(saved[0],fresh.map)};
}
