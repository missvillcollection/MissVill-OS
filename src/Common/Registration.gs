const MON_EMPLOYEE_ID_ = "EMP009";
const MON_INVITE_KEY_ = "EMP009_LINE_INVITE";

function registerMon_(payload) {
  if (typeof payload.inviteCode !== "string" || !/^[a-f0-9]{32}$/.test(payload.inviteCode)) {
    ss_fail_("INVITE", "รหัสเชิญไม่ถูกต้องหรือหมดอายุ");
  }
  const uid = ss_verifyLine_(payload.idToken);
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) ss_fail_("BUSY", "ระบบกำลังทำงาน กรุณาลองใหม่");
  try {
    ss_limited_(uid);
    const props = PropertiesService.getScriptProperties();
    const invite = readMonInvite_(props);
    if (ss_hash_(payload.inviteCode) !== invite.hash || (invite.uid && invite.uid !== uid)) {
      ss_fail_("INVITE", "รหัสเชิญไม่ถูกต้องหรือหมดอายุ");
    }
    const employee = monBinding_(uid);
    if (employee.currentUID === uid) {
      if (invite.uid !== uid) ss_fail_("BOUND", "บัญชีนี้ผูกไว้แล้ว");
      return {ok:true,bound:true,message:"ผูกบัญชี LINE เรียบร้อยแล้ว"};
    }
    if (!invite.uid) {
      invite.uid = uid;
      invite.requestedAt = new Date().toISOString();
      props.setProperty(MON_INVITE_KEY_, JSON.stringify(invite));
    }
    return {ok:true,pending:true,message:"ส่งคำขอแล้ว รอผู้ดูแลตรวจตัวบุคคลและยืนยัน"};
  } finally {
    lock.releaseLock();
  }
}

function readMonInvite_(props) {
  const raw = props.getProperty(MON_INVITE_KEY_);
  const invite = raw ? JSON.parse(raw) : null;
  if (!invite || !/^[a-f0-9]{64}$/.test(invite.hash) ||
      !Number.isFinite(invite.expiresAt) || invite.expiresAt <= Date.now()) {
    ss_fail_("INVITE", "รหัสเชิญไม่ถูกต้องหรือหมดอายุ");
  }
  return invite;
}

function monBinding_(uid) {
  const employees = ss_table_(ss_db_(), "Employees", ["Employee ID", "LINE User ID"]);
  const {sheet, values, map} = employees;
  const idOf = row => String(row[map["Employee ID"]]).trim();
  const uidOf = row => String(row[map["LINE User ID"]]).trim();
  const matches = values.slice(1).map((row, index) => ({row, number:index + 2}))
    .filter(entry => idOf(entry.row) === MON_EMPLOYEE_ID_);
  if (matches.length !== 1) ss_fail_("EMPLOYEE", "กรุณาให้ผู้ดูแลตรวจข้อมูลพนักงาน");
  const target = matches[0];
  const currentUID = uidOf(target.row);
  if ((currentUID && currentUID !== uid) ||
      values.slice(1).some(row => idOf(row) !== MON_EMPLOYEE_ID_ && uidOf(row) === uid)) {
    ss_fail_("BOUND", "บัญชีหรือพนักงานนี้ผูก LINE ไว้แล้ว");
  }
  return {sheet, currentUID, row:target.number, column:map["LINE User ID"] + 1};
}

// Run only from the Apps Script project after verifying the pending LINE ID with Mon.
function approveMonRegistration_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const props = PropertiesService.getScriptProperties();
    const invite = readMonInvite_(props);
    const verifiedLineUserId = props.getProperty("EMP009_APPROVED_LINE_USER_ID");
    if (!/^U[a-f0-9]{32}$/.test(verifiedLineUserId || "") || invite.uid !== verifiedLineUserId) {
      ss_fail_("APPROVAL", "บัญชี LINE ไม่ตรงกับคำขอที่รอตรวจสอบ");
    }
    const target = monBinding_(verifiedLineUserId);
    if (!target.currentUID) {
      target.sheet.getRange(target.row, target.column).setValue(verifiedLineUserId);
      SpreadsheetApp.flush();
    }
    props.deleteProperty("EMP009_APPROVED_LINE_USER_ID");
    return {ok:true,employeeId:MON_EMPLOYEE_ID_};
  } finally {
    lock.releaseLock();
  }
}
