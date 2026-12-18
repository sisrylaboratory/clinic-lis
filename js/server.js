/* =====================================================================
 * server.js — ตรรกะฝั่งเซิร์ฟเวอร์เดิม (Code.gs) ที่ย้ายมารันในเบราว์เซอร์
 * ทำงานผ่าน gas-shim.js ซึ่งจำลอง SpreadsheetApp / Utilities / LockService
 * และบันทึกข้อมูลลง Supabase
 * ห้ามแก้ไขไฟล์นี้ด้วยมือถ้าไม่จำเป็น: แก้ที่ Code.gs แล้วสร้างไฟล์ใหม่
 * ===================================================================== */
window.GAS_SERVER = function (SpreadsheetApp, Utilities, LockService, DriveApp, MimeType, UrlFetchApp, HtmlService) {
/**
 * Main Entry Point สำหรับ Web Application
 */
// doGet ถูกตัดออก (ใช้เฉพาะ Google Apps Script)

/**
 * กำหนดค่าหัวตาราง (Headers) ของทุกชีตในระบบ (รวม LabResults และ LabResultDetails เป็นชีตเดียว)
 */
const SHEET_HEADERS = {
  "Users": ["User_ID", "Username", "Password", "FullName", "Role", "Email", "Phone", "Status", "ForcePasswordChange", "CreatedDate", "LastLogin"],
  "Patients": ["PatientID", "RecordDate", "Prefix", "FirstName", "LastName", "CitizenID", "BirthDate", "Age", "Phone", "UIC", "CareRight", "TargetGroup", "Occupation", "Hormone", "ServiceType", "Address", "Notes", "IsDeleted"],
  "Cases": ["CaseID", "PatientID", "AssignedDoctor", "ServiceType", "Status", "RegDate", "DoctorTime", "AssignedCounselor", "IsDeleted", "CompletedBy",
  "CompletedTime", "ActionStatus", "FinalNotes", "VisitPurpose"],
  "Deleted": ["CaseID", "PatientID", "AssignedDoctor", "ServiceType", "Status", "RegDate", "DoctorTime", "AssignedCounselor", "IsDeleted", "CompletedBy", "CompletedTime", "ActionStatus", "FinalNotes", "VisitPurpose"],
  "Counseling": ["CounselingID", "CaseID", "History", "HistoryDetails", "RiskStatus", "RiskNotes", "RiskDate", "Consent2nd", "TestItems", "SenderName", "Timestamp", "PreCounsellingTime", "IsOtherCounseling", "PrepPepNotes", "OtherNotes", "PreNotes"],
  "BloodCollection": ["BloodDrawID", "CaseID", "TubeBarcodes", "Phlebotomist", "Notes", "DrawTime", "PhlebotomyTime"],
  "Specimens": ["SpecimenID", "CaseID", "SpecimenType", "Status", "Timestamp"],
  "LabOrders": ["OrderID", "CaseID", "LabNo", "ReceivedBy", "ReceiveTime", "WaitReceiveTime"],
  "LabResults": [
    "ResultID", "DetailID", "CaseID", "LabNo", 
    "HIV_Method", "HIV_Result", "HIV_Interpretation", "Syphilis_Result", "CD4_Count", "CD4_Percent", 
    "TestID", "TestName", "TestKit", "Result", "Interpretation", 
    "Remarks", "TestedBy", "TestTime", "IsDraft", "EditRemark", "IsEdited"
  ],
  "HIVTestKits": ["ItemCode", "ItemName", "LotNo", "ExpiryDate", "Quantity", "Unit"],
  "SyphilisTests": ["TestCode", "TestName", "LotNo", "ExpiryDate", "Quantity", "Unit"],
  "HormoneTests": ["TestCode", "TestName", "LotNo", "ExpiryDate", "Quantity", "Unit"],
  "Reports": ["Report_ID", "Case_ID", "ReportedBy", "ReportTime", "ApprovedBy", "ApproveTime", "PDF_URL", "NotifiedBy", "NotifyTime", "NotifyMethod"],
  "Referrals": ["ReferralID", "CaseID", "Destination", "Notes", "SenderName", "Timestamp",
    "ReferralFor", "ResultSummary", "ReferDate", "AppointmentDate", "Contact",
    "FollowUpStatus", "FollowUpDate", "FollowUpNotes", "UpdatedBy", "UpdatedTime"],
  "PrepPep": ["PrepPepID", "CaseID", "ServiceKind", "ExposureDateTime", "HoursSinceExposure", "ExposureType",
    "Eligibility", "Decision", "Destination", "AppointmentDate", "Notes", "Counselor", "Timestamp"],
  "Notifications": ["NotificationID", "Message", "Timestamp", "Status"],
  "AuditLogs": ["Timestamp", "Username", "Role", "Action", "Module", "Record_ID", "Description"],
  "Settings": ["SettingKey", "SettingValue", "Description"],
  "MasterData": ["Category", "Code", "Name", "Description"],
  "DashboardData": ["Date", "TotalCases", "CompletedCases", "Revenue"],
  "TestMaster": ["TestID", "TestName", "TestKit", "TestType", "Options", "Conditions", "Status", "InputType", "Unit", "Reference"],
  "InterpMaster": ["InterpID", "TargetTest", "TargetKit", "Conditions", "FinalResult", "ResultColor", "Status"]
};

/**
 * ฟังก์ชันช่วยตรวจสอบและเพิ่มหัวตารางให้อัตโนมัติหากชีตนั้นยังว่างอยู่
 */
function ensureSheetHeaders(sheetName, defaultHeaders) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(sheetName);
  
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }
  
  if (sheet.getLastRow() === 0 && defaultHeaders && defaultHeaders.length > 0) {
    sheet.appendRow(defaultHeaders);
    sheet.getRange(1, 1, 1, defaultHeaders.length).setFontWeight("bold").setBackground("#f3f4f6");
  } else if (defaultHeaders && defaultHeaders.length > 0 && !_HEADER_CHECKED[sheetName]) {
    // 🟢 เพิ่มหัวคอลัมน์ใหม่ต่อท้ายให้อัตโนมัติ (สำหรับชีตเดิมที่มีข้อมูลอยู่แล้ว) โดยไม่แตะข้อมูลเดิม
    const lastCol = sheet.getLastColumn();
    if (lastCol < defaultHeaders.length) {
      const missing = defaultHeaders.slice(lastCol);
      sheet.getRange(1, lastCol + 1, 1, missing.length).setValues([missing]).setFontWeight("bold").setBackground("#f3f4f6");
    }
  }
  _HEADER_CHECKED[sheetName] = true;
  return sheet;
}
var _HEADER_CHECKED = {};

// ==========================================
// 🟢 จุดประสงค์การรับบริการ (เลือกตอนลงทะเบียน)
// ==========================================
const PURPOSE_VCT = "ตรวจเลือด HIV/Syphilis";
const PURPOSE_PREP = "ปรึกษา PrEP/PEP (ไม่เจาะเลือด)";
const CASE_COL_PURPOSE = 14; // คอลัมน์ VisitPurpose ในชีต Cases (index 13)

function isPrepPurpose(caseRow) {
  return String(caseRow[13] || "").indexOf("PrEP") !== -1;
}

function getCasePurpose(caseRow) {
  return isPrepPurpose(caseRow) ? PURPOSE_PREP : PURPOSE_VCT;
}

function formatElapsed(fromDate, toDate) {
  let diffMs = Math.max(0, (toDate || new Date()) - fromDate);
  let diffMins = Math.floor(diffMs / 60000);
  let hours = Math.floor(diffMins / 60);
  let mins = diffMins % 60;
  return hours > 0 ? `${hours} ชม. ${mins} นาที` : `${mins} นาที`;
}

function formatThaiDob(val) {
  if (!val) return "-";
  let d = new Date(val);
  if (isNaN(d.getTime())) return String(val);
  return `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear() + 543}`;
}

// ==========================================
// 🟢 ตัวช่วยอ่านผล HIV / Syphilis จากชีต LabResults
// ==========================================
function classifyResultText(text) {
  let t = String(text || "").toLowerCase().trim();
  if (!t || t === "-" || t.indexOf("not done") !== -1) return "none";
  if (t.indexOf("non-reactive") !== -1 || t.indexOf("non reactive") !== -1 || t.indexOf("nonreactive") !== -1 ||
      t.indexOf("negative") !== -1 || t.indexOf("ผลลบ") !== -1 || t.indexOf("ไม่พบ") !== -1) return "negative";
  if (t.indexOf("inconclusive") !== -1 || t.indexOf("indeterminate") !== -1 || t.indexOf("สรุปไม่ได้") !== -1) return "inconclusive";
  if (t.indexOf("reactive") !== -1 || t.indexOf("positive") !== -1 || t.indexOf("ผลบวก") !== -1 || t.indexOf("พบเชื้อ") !== -1) return "positive";
  return "other";
}

function detectTestCategory(testName, testKit) {
  let n = String(testName || "").toLowerCase();
  let k = String(testKit || "").toLowerCase();
  // ใช้ชื่อการตรวจก่อน (ชุดตรวจบางตัว เช่น Duo ตรวจได้ทั้ง 2 อย่าง)
  if (n.indexOf("hiv") !== -1) return "hiv";
  if (n.indexOf("syph") !== -1 || n.indexOf("rpr") !== -1 || n.indexOf("vdrl") !== -1 || n.indexOf("tpha") !== -1 || n.indexOf("treponema") !== -1 || /\btp\b/.test(n)) return "syphilis";
  if (n.indexOf("cd4") !== -1 || n.indexOf("hormone") !== -1) return "";
  if (k.indexOf("syph") !== -1 || k.indexOf("rpr") !== -1 || k.indexOf("vdrl") !== -1 || k.indexOf("tpha") !== -1) return "syphilis";
  if (k.indexOf("hiv") !== -1 || k.indexOf("determine") !== -1 || k.indexOf("colloidal") !== -1) return "hiv";
  return "";
}

/**
 * สรุปผล HIV / Syphilis ของ 1 เคส
 * คืนค่า { hiv: {text, level}, syphilis: {text, level}, hivPositive, syphPositive, anyPositive, anyInconclusive, hasResult }
 */
function summarizeCaseResults(caseId, rData) {
  const rank = { none: 0, other: 1, negative: 2, inconclusive: 3, positive: 4 };
  let out = {
    hiv: { text: "-", level: "none" },
    syphilis: { text: "-", level: "none" },
    hivPositive: false, syphPositive: false, anyPositive: false, anyInconclusive: false, hasResult: false
  };

  for (let i = 1; i < rData.length; i++) {
    let r = rData[i];
    if (r[2] !== caseId) continue;
    out.hasResult = true;
    let cat = detectTestCategory(r[11], r[12]);
    if (!cat) continue;

    // ใช้ Interpretation ก่อน ถ้าไม่มีค่อยใช้ Result
    let interpLevel = classifyResultText(r[14]);
    let resultLevel = classifyResultText(r[13]);
    let level = (interpLevel !== "none" && interpLevel !== "other") ? interpLevel : resultLevel;
    let text = (r[14] && String(r[14]).trim() && String(r[14]).trim() !== "-") ? String(r[14]) : String(r[13] || "-");

    if (rank[level] >= rank[out[cat].level]) {
      out[cat] = { text: text, level: level };
    }
  }

  // รองรับข้อมูลเก่าที่เก็บในคอลัมน์ legacy (HIV_Result / Syphilis_Result)
  if (out.hiv.level === "none" || out.syphilis.level === "none") {
    for (let i = 1; i < rData.length; i++) {
      let r = rData[i];
      if (r[2] !== caseId) continue;
      if (out.hiv.level === "none" && r[5]) {
        let lv = classifyResultText(r[6] && r[6] !== "-" ? r[6] : r[5]);
        if (lv !== "none") out.hiv = { text: String(r[6] && r[6] !== "-" ? r[6] : r[5]), level: lv };
      }
      if (out.syphilis.level === "none" && r[7]) {
        let lv = classifyResultText(r[7]);
        if (lv !== "none") out.syphilis = { text: String(r[7]), level: lv };
      }
      break;
    }
  }

  out.hivPositive = out.hiv.level === "positive";
  out.syphPositive = out.syphilis.level === "positive";
  out.anyPositive = out.hivPositive || out.syphPositive;
  out.anyInconclusive = out.hiv.level === "inconclusive" || out.syphilis.level === "inconclusive";
  return out;
}

function getReferralForText(summary) {
  let arr = [];
  if (summary.hivPositive) arr.push("HIV");
  if (summary.syphPositive) arr.push("Syphilis");
  return arr.join(" + ");
}

/**
 * ฟังก์ชันสำหรับแปลง Username เป็น FullName สำหรับแสดงผลคอลัมน์ผู้ดำเนินการ
 */
function getFullNameByUsername(username) {
  if (!username || username === "-" || username === "Unknown" || username.startsWith("(")) return username;
  try {
    const userSheet = ensureSheetHeaders("Users", SHEET_HEADERS["Users"]);
    const uData = userSheet.getDataRange().getValues();
    for (let u = 1; u < uData.length; u++) {
      let dbUsername = String(uData[u][1] || "").trim();
      let dbFullName = String(uData[u][3] || "").trim();
      if (dbUsername === String(username).trim()) {
        return dbFullName || username;
      }
    }
  } catch(e) {}
  return username;
}

/**
 * ฟังก์ชันสำหรับ Initialize Database
 */
function setupSystem() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  for (const [sheetName, headers] of Object.entries(SHEET_HEADERS)) {
    ensureSheetHeaders(sheetName, headers);
  }

  const sheet1 = ss.getSheetByName("แผ่นที่ 1") || ss.getSheetByName("Sheet1");
  if (sheet1 && ss.getSheets().length > 1) {
    ss.deleteSheet(sheet1);
  }

  const userSheet = ss.getSheetByName("Users");
  if (userSheet.getLastRow() <= 1) {
    const adminUser = ["USR001", "admin", "1234", "System Administrator", "Admin", "-", "-", "Active", "TRUE", new Date(), ""];
    userSheet.appendRow(adminUser);
  }

  const kitSheet = ss.getSheetByName("HIVTestKits");
  if (kitSheet.getLastRow() <= 1) {
    kitSheet.appendRow(["HIV-01", "Determine HIV Early Detect", "LOT2026A", "2027-12-31", 120, "Test"]);
    kitSheet.appendRow(["HIV-02", "Bioline HIV/Syphilis Duo", "LOT2026B", "2027-06-30", 85, "Test"]);
    kitSheet.appendRow(["TUBE-01", "EDTA Tube (Purple)", "EDTA-88", "2028-01-15", 500, "Tube"]);
  }
  
  console.log("System setup completed successfully!");
}

/**
 * Helper: บันทึก Audit Log
 */
function writeAuditLog(username, role, action, module, recordId, description) {
  try {
    const sheet = ensureSheetHeaders("AuditLogs", SHEET_HEADERS["AuditLogs"]);
    sheet.appendRow([new Date(), username, role, action, module, recordId, description]);
  } catch (e) {
    console.error("Audit Log Error: " + e.message);
  }
}

function hashPassword(password) {
  const rawHash = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, password, Utilities.Charset.UTF_8);
  let txtHash = '';
  for (let i = 0; i < rawHash.length; i++) {
    let hashVal = rawHash[i];
    if (hashVal < 0) hashVal += 256;
    if (hashVal.toString(16).length == 1) txtHash += '0';
    txtHash += hashVal.toString(16);
  }
  return txtHash;
}

function loginUser(username, password) {
  try {
    const sheet = ensureSheetHeaders("Users", SHEET_HEADERS["Users"]);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      let row = data[i];
      let dbUser = String(row[1] || "").trim();
      let dbPass = String(row[2] || "").trim();
      let status = String(row[7] || "").trim();
      
      let inputUser = String(username || "").trim();
      let inputPass = String(password || "").trim();
      
      if (dbUser === inputUser && dbPass === inputPass) {
        if (status !== "Active") {
          return { success: false, message: "บัญชีผู้ใช้นี้ถูกระงับการใช้งาน", errorCode: "USER_INACTIVE" };
        }
        
        let userInfo = {
          userId: row[0],
          username: row[1],
          fullName: row[3],
          role: row[4],
          email: row[5] || "",
          phone: row[6] || "",
          profilePic: row[11] || "",
          forceChange: String(row[8]).toUpperCase() === "TRUE"
        };
        
        sheet.getRange(i + 1, 11).setValue(new Date());
        writeAuditLog(userInfo.username, userInfo.role, "LOGIN", "Auth", userInfo.userId, "User logged in successfully");
        
        return { success: true, message: "เข้าสู่ระบบสำเร็จ", data: userInfo };
      }
    }
    
    return { success: false, message: "ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง", errorCode: "INVALID_CREDENTIALS" };
  } catch (e) {
    return { success: false, message: "เกิดข้อผิดพลาดในการเชื่อมต่อฐานข้อมูล: " + e.message, errorCode: "DB_ERROR" };
  }
}

function generateUIC(firstName, lastName, birthDateStr) {
  try {
    const fMatch = (firstName || "").match(/[ก-ฮa-zA-Z]/);
    const lMatch = (lastName || "").match(/[ก-ฮa-zA-Z]/);
    const fChar = fMatch ? fMatch[0] : "X";
    const lChar = lMatch ? lMatch[0] : "X";

    const d = new Date(birthDateStr);
    const dd = String(d.getDate()).padStart(2, '0');
    const mm = String(d.getMonth() + 1).padStart(2, '0');
    const yy = String(d.getFullYear() + 543).slice(-2); 
    return (fChar + lChar + dd + mm + yy).toUpperCase();
  } catch(e) {
    return "";
  }
}

function registerPatientAndCase(formData, userInfo) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);

    const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    
    let recordDate = new Date();
    if (formData.regDate) {
      let d = new Date(formData.regDate);
      d.setHours(recordDate.getHours(), recordDate.getMinutes(), recordDate.getSeconds());
      recordDate = d;
    }

    const uic = generateUIC(formData.firstName, formData.lastName, formData.birthDate);
    const dateStr = Utilities.formatDate(recordDate, "Asia/Bangkok", "yyMMdd");
    const regDateOnly = Utilities.formatDate(recordDate, "Asia/Bangkok", "yyyy-MM-dd");
    
    const baseCaseId = dateStr + "-" + uic; 
    
    let pData = patientSheet.getDataRange().getValues();
    let cData = caseSheet.getDataRange().getValues();
    
    let patientId = "";
    let isNewPatient = true;
    let pRowIndex = -1;
    let inputCitizenId = String(formData.citizenId || "").trim();
    
    if (inputCitizenId !== "") {
      for(let i=1; i<pData.length; i++) {
         if(String(pData[i][5] || "").trim() === inputCitizenId) {
            patientId = pData[i][0];
            pRowIndex = i + 1;
            isNewPatient = false;
            break;
         }
      }
    }

    if (!isNewPatient && patientId !== "") {
       for(let i=1; i < cData.length; i++) {
          if(cData[i][1] === patientId && String(cData[i][8]) !== "TRUE") {
             let existingCaseDate = cData[i][5];
             let existingDateOnly = "";
             if (existingCaseDate instanceof Date) {
               existingDateOnly = Utilities.formatDate(existingCaseDate, "Asia/Bangkok", "yyyy-MM-dd");
             } else {
               existingDateOnly = Utilities.formatDate(new Date(existingCaseDate), "Asia/Bangkok", "yyyy-MM-dd");
             }
             
             if (existingDateOnly === regDateOnly) {
                lock.releaseLock();
                let thaiDateStr = Utilities.formatDate(recordDate, "Asia/Bangkok", "dd/MM/yyyy");
                return { success: false, message: `เลขบัตรประชาชน ${inputCitizenId} ได้ลงทะเบียนในวันที่ ${thaiDateStr} ไปเรียบร้อยแล้ว ไม่สามารถลงทะเบียนซ้ำในวันเดียวกันได้` };
             }
          }
       }
    }

    let finalCaseId = baseCaseId;
    let collisionCount = 0;
    
    for(let i=1; i < cData.length; i++) {
       let existingCaseId = String(cData[i][0]);
       if(existingCaseId.startsWith(baseCaseId) && String(cData[i][8]) !== "TRUE") {
          collisionCount++;
       }
    }
    
    if (collisionCount > 0) {
        finalCaseId = baseCaseId + "-" + collisionCount;
    }

    let visitCount = 1;
    if (!isNewPatient && patientId !== "") {
       let previousCases = 0;
       for(let i=1; i < cData.length; i++) {
          if(cData[i][1] === patientId && String(cData[i][8]) !== "TRUE") {
             previousCases++;
          }
       }
       visitCount = previousCases + 1;
    }

    if(isNewPatient) {
       patientId = "PAT-" + new Date().getTime();
       patientSheet.appendRow([
         patientId, recordDate, formData.prefix, formData.firstName, formData.lastName, 
         "'" + formData.citizenId, formData.birthDate, formData.age, "'" + formData.phone, uic,
         formData.careRight, formData.targetGroup, formData.occupation, formData.hormone,
         formData.serviceType, formData.address, formData.notes, "FALSE"
       ]);
    } else {
       patientSheet.getRange(pRowIndex, 3).setValue(formData.prefix);
       patientSheet.getRange(pRowIndex, 4).setValue(formData.firstName);
       patientSheet.getRange(pRowIndex, 5).setValue(formData.lastName);
       patientSheet.getRange(pRowIndex, 7).setValue(formData.birthDate);
       patientSheet.getRange(pRowIndex, 8).setValue(formData.age);
       patientSheet.getRange(pRowIndex, 9).setValue("'" + formData.phone);
       patientSheet.getRange(pRowIndex, 10).setValue(uic);
       patientSheet.getRange(pRowIndex, 11).setValue(formData.careRight);
       patientSheet.getRange(pRowIndex, 12).setValue(formData.targetGroup);
       patientSheet.getRange(pRowIndex, 13).setValue(formData.occupation);
       patientSheet.getRange(pRowIndex, 14).setValue(formData.hormone);
       patientSheet.getRange(pRowIndex, 16).setValue(formData.address);
       patientSheet.getRange(pRowIndex, 17).setValue(formData.notes);
    }
    
    const visitPurpose = String(formData.visitPurpose || "").indexOf("PrEP") !== -1 ? PURPOSE_PREP : PURPOSE_VCT;
    caseSheet.appendRow([finalCaseId, patientId, "", formData.serviceType, "ลงทะเบียนสำเร็จ (REGISTERED)", recordDate, "", "", "FALSE", userInfo ? userInfo.username : "Unknown", "", "", "", visitPurpose]);

    sendLineNotify(`\n🆕 ลงทะเบียนเคส ${isNewPatient ? '(รายใหม่)' : '(รายเก่า)'}\nCase ID: ${finalCaseId}\nUIC: ${uic}\nบริการ: ${formData.serviceType}\nจุดประสงค์: ${visitPurpose}`);

    lock.releaseLock();
    return { success: true, message: "บันทึกข้อมูลเรียบร้อย", data: { caseId: finalCaseId, uic: uic, visitCount: visitCount, visitPurpose: visitPurpose } };
  } catch (e) {
    return { success: false, message: "Error: " + e.message };
  }
}

function getVisitCountsMap(caseData) {
  let counts = {};
  for(let i=1; i<caseData.length; i++) {
     if(String(caseData[i][8]) !== "TRUE") {
        let pid = caseData[i][1];
        counts[pid] = (counts[pid] || 0) + 1;
     }
  }
  return counts;
}

function getPatientTypeHtml(count) {
  if(count <= 1) return `<span class="badge badge-green" style="font-size:10px;">รายใหม่</span>`;
  return `<span class="badge badge-blue" style="font-size:10px;">รายเก่า (ครั้งที่ ${count})</span>`;
}

function getPatientList() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
  const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
  const patientData = patientSheet.getDataRange().getValues();
  const caseData = caseSheet.getDataRange().getValues();
  const visitCounts = getVisitCountsMap(caseData);
  
  let list = [];
  for (let i = caseData.length - 1; i >= 1; i--) {
    let c = caseData[i];
    if (c[8] === true || c[8] === "TRUE") continue; 
    let p = patientData.find(row => row[0] === c[1]);
    if (p) {
      list.push({
        caseId: c[0], patientId: p[0], citizenId: p[5], uic: p[9],
        fullName: String(p[2] || "") + String(p[3] || "") + " " + String(p[4] || ""),
        serviceType: c[3], status: c[4],
        regTime: Utilities.formatDate(new Date(c[5]), "Asia/Bangkok", "dd/MM/yyyy HH:mm"),
        patientType: getPatientTypeHtml(visitCounts[p[0]] || 1)
      });
    }
  }
  return { success: true, data: list };
}

function getCounselingQueue() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
  const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
  const caseData = caseSheet.getDataRange().getValues();
  const patientData = patientSheet.getDataRange().getValues();
  const visitCounts = getVisitCountsMap(caseData);
  
  let queue = [];
  let now = new Date(); 
  
  for (let i = 1; i < caseData.length; i++) {
    let status = String(caseData[i][4] || "");
    if ((status === "REGISTERED" || status.includes("ลงทะเบียน") || status === "กำลังให้คำปรึกษา (Pre-Counselling)" || status.includes("Pre-Counselling")) && String(caseData[i][8]) !== "TRUE") {
      // 🟢 เคสที่มาปรึกษา PrEP/PEP (ไม่เจาะเลือด) แยกไปอยู่คิว PrEP/PEP
      if (isPrepPurpose(caseData[i])) continue;
      let p = patientData.find(row => row[0] === caseData[i][1]);
      if (p) {
        let dobStr = "";
        if (p[6]) {
          let d = new Date(p[6]);
          dobStr = !isNaN(d.getTime()) ? `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear() + 543}` : p[6];
        }

        let regTimeObj = new Date(caseData[i][5]);
        let diffMs = Math.max(0, now - regTimeObj);
        let diffMins = Math.floor(diffMs / 60000);
        let hours = Math.floor(diffMins / 60);
        let mins = diffMins % 60;
        let elapsedTime = hours > 0 ? `${hours} ชม. ${mins} นาที` : `${mins} นาที`;

        queue.push({
          caseId: caseData[i][0], 
          patientId: p[0], 
          uic: p[9],
          prefix: p[2] || "",         
          firstName: p[3] || "",      
          lastName: p[4] || "",       
          fullName: (p[2] || "") + (p[3] || "") + " " + (p[4] || ""), 
          birthDate: dobStr,
          targetGroup: p[11] || "-", 
          age: p[7] || "-",
          citizenId: String(p[5] || "-").replace(/'/g, ""), 
          serviceType: caseData[i][3],
          notes: p[16] || "-",
          elapsedTime: elapsedTime,
          regTime: Utilities.formatDate(regTimeObj, "Asia/Bangkok", "dd/MM/yyyy HH:mm"),
          patientType: getPatientTypeHtml(visitCounts[p[0]] || 1),
          assignedCounselor: String(caseData[i][7] || "").trim(),
          visitPurpose: getCasePurpose(caseData[i])
        });
      }
    }
  }
  return { success: true, data: queue };
}

// ==========================================
// 🟢 งานให้คำปรึกษารับ PrEP/PEP (ไม่เจาะเลือด)
// ==========================================
function getPrepPepQueue() {
  const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
  const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
  const caseData = caseSheet.getDataRange().getValues();
  const patientData = patientSheet.getDataRange().getValues();
  const visitCounts = getVisitCountsMap(caseData);
  const now = new Date();

  let queue = [];
  for (let i = 1; i < caseData.length; i++) {
    if (String(caseData[i][8]) === "TRUE" || !isPrepPurpose(caseData[i])) continue;
    let status = String(caseData[i][4] || "");
    if (!(status === "REGISTERED" || status.includes("ลงทะเบียน") || status.includes("Pre-Counselling") || status.includes("กำลังให้คำปรึกษา"))) continue;

    let p = patientData.find(row => row[0] === caseData[i][1]);
    if (!p) continue;
    let regTimeObj = new Date(caseData[i][5]);
    queue.push({
      caseId: caseData[i][0],
      patientId: p[0],
      uic: p[9],
      firstName: p[3] || "",
      lastName: p[4] || "",
      fullName: (p[2] || "") + (p[3] || "") + " " + (p[4] || ""),
      birthDate: formatThaiDob(p[6]),
      targetGroup: p[11] || "-",
      age: p[7] || "-",
      citizenId: String(p[5] || "-").replace(/'/g, ""),
      phone: String(p[8] || "-").replace(/'/g, ""),
      serviceType: caseData[i][3],
      notes: p[16] || "-",
      elapsedTime: formatElapsed(regTimeObj, now),
      regTime: Utilities.formatDate(regTimeObj, "Asia/Bangkok", "dd/MM/yyyy HH:mm"),
      patientType: getPatientTypeHtml(visitCounts[p[0]] || 1),
      assignedCounselor: String(caseData[i][7] || "").trim()
    });
  }
  return { success: true, data: queue };
}

/**
 * บันทึกการให้คำปรึกษา PrEP/PEP แล้วปิดเคส (ไม่ส่งห้องเจาะเลือด)
 * formData: { caseId, serviceKind, exposureDateTime, hoursSinceExposure, exposureType, eligibility, decision, destination, appointmentDate, notes }
 */
function savePrepPepCounseling(formData, userInfo) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);

    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const prepSheet = ensureSheetHeaders("PrepPep", SHEET_HEADERS["PrepPep"]);
    const cnsSheet = ensureSheetHeaders("Counseling", SHEET_HEADERS["Counseling"]);
    const cData = caseSheet.getDataRange().getValues();
    const now = new Date();
    const counselorName = userInfo ? (userInfo.fullName || userInfo.username) : "Unknown";

    let rowIndex = -1;
    let regTime = now;
    for (let i = 1; i < cData.length; i++) {
      if (cData[i][0] === formData.caseId && String(cData[i][8]) !== "TRUE") {
        rowIndex = i + 1;
        regTime = new Date(cData[i][5]);
        break;
      }
    }
    if (rowIndex === -1) {
      lock.releaseLock();
      return { success: false, message: "ไม่พบข้อมูลเคส (อาจถูกลบแล้ว)" };
    }

    prepSheet.appendRow([
      "PRP-" + now.getTime(), formData.caseId, formData.serviceKind || "-",
      formData.exposureDateTime || "-", formData.hoursSinceExposure || "-", formData.exposureType || "-",
      formData.eligibility || "-", formData.decision || "-", formData.destination || "-",
      formData.appointmentDate || "-", formData.notes || "", counselorName, now
    ]);

    // บันทึกลงชีต Counseling ด้วย เพื่อให้แท็บ "ให้คำปรึกษาอื่นๆ" และรายงานเดิมแสดงผลได้
    let summary = `${formData.serviceKind || "PrEP/PEP"} | ผลประเมิน: ${formData.eligibility || "-"} | ผลการปรึกษา: ${formData.decision || "-"}`;
    if (formData.destination) summary += ` | ส่งรับยาที่: ${formData.destination}`;
    if (formData.appointmentDate) summary += ` | นัด: ${formData.appointmentDate}`;
    if (formData.notes) summary += ` | ${formData.notes}`;

    cnsSheet.appendRow([
      "CNS-" + now.getTime(), formData.caseId, "-", "", "-", "", "", "-", "-",
      counselorName, now, formatElapsed(regTime, now), "TRUE", summary, "", formData.notes || "-"
    ]);

    caseSheet.getRange(rowIndex, 5).setValue("เสร็จสิ้น (Completed)");
    caseSheet.getRange(rowIndex, 8).setValue(userInfo.username);
    caseSheet.getRange(rowIndex, 10).setValue(userInfo.username);
    caseSheet.getRange(rowIndex, 11).setValue(now);
    caseSheet.getRange(rowIndex, 13).setValue("PrEP/PEP: " + (formData.decision || "-"));

    writeAuditLog(userInfo.username, userInfo.role, "CREATE", "PrEP/PEP", formData.caseId, summary);
    lock.releaseLock();
    return { success: true, message: "บันทึกการให้คำปรึกษา PrEP/PEP และปิดเคสเรียบร้อย" };
  } catch (e) {
    return { success: false, message: "Error: " + e.message };
  }
}

/**
 * เปลี่ยนจุดประสงค์ของเคส (เช่น มาปรึกษา PrEP แต่ต้องการตรวจเลือดด้วย)
 */
function changeCasePurpose(caseId, newPurpose, userInfo) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const cData = caseSheet.getDataRange().getValues();
    const purpose = String(newPurpose || "").indexOf("PrEP") !== -1 ? PURPOSE_PREP : PURPOSE_VCT;
    for (let i = 1; i < cData.length; i++) {
      if (cData[i][0] === caseId && String(cData[i][8]) !== "TRUE") {
        caseSheet.getRange(i + 1, CASE_COL_PURPOSE).setValue(purpose);
        writeAuditLog(userInfo.username, userInfo.role, "UPDATE", "Counseling", caseId, "Changed visit purpose to " + purpose);
        lock.releaseLock();
        return { success: true, message: "ย้ายเคสไปคิว " + purpose + " เรียบร้อย" };
      }
    }
    lock.releaseLock();
    return { success: false, message: "ไม่พบข้อมูลเคส" };
  } catch (e) {
    return { success: false, message: "Error: " + e.message };
  }
}

function assignCounselor(caseId, userInfo) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const cData = caseSheet.getDataRange().getValues();
    
    for (let i = 1; i < cData.length; i++) {
      if (cData[i][0] === caseId) {
        if (String(cData[i][8]) === "TRUE") {
          lock.releaseLock();
          return { success: false, message: "ไม่พบข้อมูลเคส (ถูกลบแล้ว)" };
        }
        let currentAssigned = String(cData[i][7] || "").trim();
        if (currentAssigned && currentAssigned !== userInfo.username) {
           lock.releaseLock();
           return { success: false, message: `เคสนี้ถูกรับไปแล้วโดย ${currentAssigned}` };
        }
        
        caseSheet.getRange(i + 1, 8).setValue(userInfo.username);
        caseSheet.getRange(i + 1, 5).setValue("กำลังให้คำปรึกษา (Pre-Counselling)");
        caseSheet.getRange(i + 1, 10).setValue(userInfo.username);

        writeAuditLog(userInfo.username, userInfo.role, "ASSIGN", "Counseling", caseId, "Assigned case and set pre-counselling status");
        
        lock.releaseLock();
        return { success: true, message: "เรียกคิวสำเร็จ" };
      }
    }
    lock.releaseLock();
    return { success: false, message: "ไม่พบข้อมูลเคส" };
  } catch (e) {
    return { success: false, message: "Error: " + e.message };
  }
}

function saveCounselingData(formData, userInfo) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    let counselingSheet = ensureSheetHeaders("Counseling", SHEET_HEADERS["Counseling"]);
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const cData = caseSheet.getDataRange().getValues();
    
    let regTime = new Date(); 
    for (let i = 1; i < cData.length; i++) {
      if (cData[i][0] === formData.caseId) {
        if (String(cData[i][8]) === "TRUE") continue;
        regTime = new Date(cData[i][5]); 
        let nextStatus = formData.isOtherCounseling ? "เสร็จสิ้น (Completed)" : "รอเจาะเลือด (Waiting-Blood Draw)";
        caseSheet.getRange(i + 1, 5).setValue(nextStatus);
        caseSheet.getRange(i + 1, 8).setValue(userInfo.username);
        caseSheet.getRange(i + 1, 10).setValue(userInfo.username);
        
        if (formData.isOtherCounseling) {
          caseSheet.getRange(i + 1, 11).setValue(new Date());
        }
        break;
      }
    }

    let now = new Date();
    let diffMs = Math.max(0, now - regTime); 
    let diffMins = Math.floor(diffMs / 60000);
    let hours = Math.floor(diffMins / 60);
    let mins = diffMins % 60;
    let preCounsellingTime = hours > 0 ? `${hours} ชม. ${mins} นาที` : `${mins} นาที`;
    
    const counselingId = "CNS-" + now.getTime();
    counselingSheet.appendRow([
      counselingId, formData.caseId, formData.history, formData.historyDetails, formData.riskStatus, formData.riskNotes, formData.riskDate,
      formData.consent2nd || "-", formData.testItems || "-", formData.senderName, now, preCounsellingTime,
      formData.isOtherCounseling ? "TRUE" : "FALSE", formData.prepPepNotes || "", formData.otherNotes || "",
      formData.preNotes || "-"
    ]);
    
    let logDesc = formData.isOtherCounseling ? "Completed counseling for other topics" : "Completed counseling and sent to blood draw";
    writeAuditLog(userInfo.username, userInfo.role, "UPDATE", "Counseling", formData.caseId, logDesc);
    lock.releaseLock();
    return { success: true, message: formData.isOtherCounseling ? "บันทึกการให้คำปรึกษาและปิดเคสสำเร็จ" : "บันทึกข้อมูลการให้คำปรึกษาสำเร็จ" };
  } catch (e) { return { success: false, message: "Error: " + e.message }; }
}

function getPostCounselingQueue() {
  const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
  const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
  const caseData = caseSheet.getDataRange().getValues();
  const patientData = patientSheet.getDataRange().getValues();
  const visitCounts = getVisitCountsMap(caseData);
  
  let reportData = [];
  const repSheet = ensureSheetHeaders("Reports", SHEET_HEADERS["Reports"]);
  if (repSheet.getLastRow() > 0) {
    reportData = repSheet.getDataRange().getValues();
  }

  let cnsData = [];
  const cnsSheet = ensureSheetHeaders("Counseling", SHEET_HEADERS["Counseling"]);
  if (cnsSheet.getLastRow() > 0) {
    cnsData = cnsSheet.getDataRange().getValues();
  }

  // 🟢 ดึงผลแล็บและข้อมูลส่งต่อ เพื่อแสดงผล HIV/Syphilis และแจ้งเตือนเคสผลบวก
  let rData = [];
  const resSheet = ensureSheetHeaders("LabResults", SHEET_HEADERS["LabResults"]);
  if (resSheet.getLastRow() > 0) rData = resSheet.getDataRange().getValues();

  let refData = [];
  const refSheet = ensureSheetHeaders("Referrals", SHEET_HEADERS["Referrals"]);
  if (refSheet.getLastRow() > 0) refData = refSheet.getDataRange().getValues();

  let queue = [];

  for (let i = 1; i < caseData.length; i++) {
    let status = String(caseData[i][4] || "");

    if (String(caseData[i][8]) !== "TRUE" && !isPrepPurpose(caseData[i]) && status !== "REGISTERED" && !status.includes("ลงทะเบียน") && !status.includes("กำลังให้คำปรึกษา")) {
      let caseId = caseData[i][0];
      let assignedCounselor = String(caseData[i][7] || "").trim();
      
      let isOtherCounseling = false;
      for (let j = cnsData.length - 1; j >= 1; j--) {
        if (cnsData[j][1] === caseId) {
          isOtherCounseling = (String(cnsData[j][12]).toUpperCase() === "TRUE");
          break;
        }
      }
      
      if (isOtherCounseling) continue;

      let p = patientData.find(row => row[0] === caseData[i][1]);
      
      if (p) {
        let dobStr = "";
        if (p[6]) {
          let d = new Date(p[6]);
          dobStr = !isNaN(d.getTime()) ? `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear() + 543}` : p[6];
        }

        let repRow = reportData.find(row => row[1] === caseId);
        let pdfUrl = repRow ? repRow[6] : "";

        // แสดงผลเฉพาะเคสที่อนุมัติผลแล้ว (มีใน Reports) เพื่อไม่ให้เห็นผลที่ยังไม่ผ่านการตรวจสอบ
        let summary = repRow ? summarizeCaseResults(caseId, rData) : null;
        let refRow = refData.find(row => row[1] === caseId);

        queue.push({
          hivResult: summary ? summary.hiv.text : "รอผล",
          hivLevel: summary ? summary.hiv.level : "none",
          syphResult: summary ? summary.syphilis.text : "รอผล",
          syphLevel: summary ? summary.syphilis.level : "none",
          isPositive: summary ? summary.anyPositive : false,
          isInconclusive: summary ? summary.anyInconclusive : false,
          referralFor: summary ? getReferralForText(summary) : "",
          hasReferral: !!refRow,
          referralDestination: refRow ? refRow[2] : "",
          caseId: caseId,
          patientId: p[0],
          uic: p[9],
          firstName: p[3] || "",
          lastName: p[4] || "",
          birthDate: dobStr,
          targetGroup: p[11] || "-",
          age: p[7] || "-",
          citizenId: String(p[5] || "-").replace(/'/g, ""),
          serviceType: caseData[i][3],
          status: status,
          pdfUrl: pdfUrl,
          notes: p[16] || "-",
          regTime: Utilities.formatDate(new Date(caseData[i][5]), "Asia/Bangkok", "dd/MM/yyyy HH:mm"),
          patientType: getPatientTypeHtml(visitCounts[p[0]] || 1),
          assignedCounselor: assignedCounselor
        });
      }
    }
  }
  return { success: true, data: queue };
}

function getCounselorList() {
  try {
    const sheet = ensureSheetHeaders("Users", SHEET_HEADERS["Users"]);
    const data = sheet.getDataRange().getValues();
    let counselors = [];
    
    for (let i = 1; i < data.length; i++) {
      let role = String(data[i][4] || "").trim();
      let status = String(data[i][7] || "").trim();
      if (status === "Active") {
        counselors.push({
          username: data[i][1],
          fullName: data[i][3],
          role: role
        });
      }
    }
    return { success: true, data: counselors };
  } catch(e) {
    return { success: false, message: e.message };
  }
}

function transferCaseCounselor(caseId, newCounselorUsername, userInfo) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const cData = caseSheet.getDataRange().getValues();
    
    let found = false;
    for (let i = 1; i < cData.length; i++) {
      if (cData[i][0] === caseId && String(cData[i][8]) !== "TRUE") {
        caseSheet.getRange(i + 1, 8).setValue(newCounselorUsername);
        found = true;
        break;
      }
    }
    
    if (!found) {
      lock.releaseLock();
      return { success: false, message: "ไม่พบข้อมูล Case นี้ในระบบ" };
    }
    
    writeAuditLog(userInfo.username, userInfo.role, "TRANSFER", "Counseling", caseId, `Transferred case to ${newCounselorUsername}`);
    lock.releaseLock();
    return { success: true, message: "ย้ายเคสสำเร็จเรียบร้อยแล้ว" };
  } catch(e) {
    return { success: false, message: "Error: " + e.message };
  }
}

// ==========================================
// 🟢 บริการส่งต่อ (Referral) — สำหรับเคสผล HIV / Syphilis เป็นบวก
// ==========================================
const REFERRAL_STATUS_DEFAULT = "ส่งต่อแล้ว - รอติดตาม";

/**
 * สร้างแถวข้อมูลส่งต่อ (16 คอลัมน์ ตาม SHEET_HEADERS.Referrals)
 */
function buildReferralRow(caseId, data, userInfo, summary) {
  const now = new Date();
  let resultText = summary ? `HIV: ${summary.hiv.text} | Syphilis: ${summary.syphilis.text}` : "-";
  let referralFor = data.referralFor || (summary ? getReferralForText(summary) : "") || "-";
  return [
    "REF-" + now.getTime(), caseId, data.destination || "-", data.notes || data.refNotes || "",
    userInfo ? userInfo.username : "Unknown", now,
    referralFor, resultText, data.referDate || Utilities.formatDate(now, "Asia/Bangkok", "yyyy-MM-dd"),
    data.appointmentDate || "", data.contact || "",
    data.followUpStatus || REFERRAL_STATUS_DEFAULT, "", "", "", ""
  ];
}

function getCaseResultSummaryById(caseId) {
  const resSheet = ensureSheetHeaders("LabResults", SHEET_HEADERS["LabResults"]);
  const rData = resSheet.getLastRow() > 0 ? resSheet.getDataRange().getValues() : [];
  return summarizeCaseResults(caseId, rData);
}

/**
 * บันทึกการส่งต่อจากแท็บ "งานส่งต่อ" (เคสผลบวกที่ยังไม่ได้ส่งต่อ)
 * ไม่เปลี่ยนสถานะเคส เพื่อให้ขั้นตอนแจ้งผล (Post-Counseling) ยังทำต่อได้ตามปกติ
 */
function saveReferralCase(formData, userInfo) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);

    if (!formData.destination) {
      lock.releaseLock();
      return { success: false, message: "กรุณาระบุสถานพยาบาลปลายทาง" };
    }

    let refSheet = ensureSheetHeaders("Referrals", SHEET_HEADERS["Referrals"]);
    const refData = refSheet.getDataRange().getValues();
    for (let i = 1; i < refData.length; i++) {
      if (refData[i][1] === formData.caseId) {
        lock.releaseLock();
        return { success: false, message: "เคสนี้มีข้อมูลการส่งต่อแล้ว กรุณาใช้ปุ่ม 'อัปเดตการติดตาม'" };
      }
    }

    const summary = getCaseResultSummaryById(formData.caseId);
    refSheet.appendRow(buildReferralRow(formData.caseId, formData, userInfo, summary));

    writeAuditLog(userInfo.username, userInfo.role, "CREATE", "Referral", formData.caseId, "Referred patient to " + formData.destination);
    sendLineNotify(`\n🏥 ส่งต่อเคสผลบวก\nCase ID: ${formData.caseId}\nส่งต่อเรื่อง: ${formData.referralFor || getReferralForText(summary) || "-"}\nปลายทาง: ${formData.destination}`);
    lock.releaseLock();
    return { success: true, message: "บันทึกข้อมูลการส่งต่อสำเร็จ" };
  } catch(e) {
    return { success: false, message: e.message };
  }
}

/**
 * อัปเดตผลการติดตามหลังส่งต่อ
 * formData: { referralId, destination, appointmentDate, contact, followUpStatus, followUpDate, followUpNotes }
 */
function updateReferralFollowUp(formData, userInfo) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    const refSheet = ensureSheetHeaders("Referrals", SHEET_HEADERS["Referrals"]);
    const refData = refSheet.getDataRange().getValues();
    for (let i = 1; i < refData.length; i++) {
      if (refData[i][0] === formData.referralId) {
        const row = i + 1;
        if (formData.destination) refSheet.getRange(row, 3).setValue(formData.destination);
        refSheet.getRange(row, 10).setValue(formData.appointmentDate || "");
        refSheet.getRange(row, 11).setValue(formData.contact || "");
        refSheet.getRange(row, 12).setValue(formData.followUpStatus || REFERRAL_STATUS_DEFAULT);
        refSheet.getRange(row, 13).setValue(formData.followUpDate || "");
        refSheet.getRange(row, 14).setValue(formData.followUpNotes || "");
        refSheet.getRange(row, 15).setValue(userInfo.username);
        refSheet.getRange(row, 16).setValue(new Date());
        writeAuditLog(userInfo.username, userInfo.role, "UPDATE", "Referral", refData[i][1], "Follow-up: " + (formData.followUpStatus || "-"));
        lock.releaseLock();
        return { success: true, message: "อัปเดตข้อมูลการติดตามเรียบร้อย" };
      }
    }
    lock.releaseLock();
    return { success: false, message: "ไม่พบข้อมูลการส่งต่อ" };
  } catch (e) {
    return { success: false, message: "Error: " + e.message };
  }
}

function fmtDateCell(val) {
  if (!val) return "";
  if (val instanceof Date) return Utilities.formatDate(val, "Asia/Bangkok", "yyyy-MM-dd");
  return String(val);
}

/**
 * คิวงานส่งต่อ
 *  - pending: เคสที่อนุมัติผลแล้ว ผล HIV หรือ Syphilis เป็นบวก แต่ยังไม่มีข้อมูลการส่งต่อ
 *  - referred: เคสที่ส่งต่อแล้ว พร้อมสถานะการติดตาม
 */
function getReferralQueue() {
  const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
  const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
  const caseData = caseSheet.getDataRange().getValues();
  const patientData = patientSheet.getDataRange().getValues();

  const refSheet = ensureSheetHeaders("Referrals", SHEET_HEADERS["Referrals"]);
  const refData = refSheet.getLastRow() > 0 ? refSheet.getDataRange().getValues() : [];
  const repSheet = ensureSheetHeaders("Reports", SHEET_HEADERS["Reports"]);
  const repData = repSheet.getLastRow() > 0 ? repSheet.getDataRange().getValues() : [];
  const resSheet = ensureSheetHeaders("LabResults", SHEET_HEADERS["LabResults"]);
  const rData = resSheet.getLastRow() > 0 ? resSheet.getDataRange().getValues() : [];
  const orderSheet = ensureSheetHeaders("LabOrders", SHEET_HEADERS["LabOrders"]);
  const oData = orderSheet.getLastRow() > 0 ? orderSheet.getDataRange().getValues() : [];

  let approvedCases = {};
  for (let i = 1; i < repData.length; i++) approvedCases[repData[i][1]] = true;

  const uData = ensureSheetHeaders("Users", SHEET_HEADERS["Users"]).getDataRange().getValues();
  let userNames = {};
  for (let u = 1; u < uData.length; u++) userNames[String(uData[u][1] || "").trim()] = String(uData[u][3] || "").trim();
  const nameOf = (username) => userNames[String(username || "").trim()] || String(username || "-");

  let pending = [];
  let referred = [];

  for (let i = caseData.length - 1; i >= 1; i--) {
    if (String(caseData[i][8]) === "TRUE") continue;
    let caseId = caseData[i][0];
    let refRow = refData.find(row => row[1] === caseId);
    let isApproved = approvedCases[caseId] === true;
    if (!refRow && !isApproved) continue;

    let summary = summarizeCaseResults(caseId, rData);
    if (!refRow && !summary.anyPositive) continue;

    let p = patientData.find(row => row[0] === caseData[i][1]);
    if (!p) continue;
    let order = oData.find(row => row[1] === caseId);

    let item = {
      caseId: caseId,
      patientId: p[0],
      uic: p[9],
      fullName: (p[2] || "") + (p[3] || "") + " " + (p[4] || ""),
      phone: String(p[8] || "-").replace(/'/g, ""),
      citizenId: String(p[5] || "-").replace(/'/g, ""),
      targetGroup: p[11] || "-",
      age: p[7] || "-",
      labNo: order ? order[2] : "-",
      caseStatus: String(caseData[i][4] || ""),
      regTime: Utilities.formatDate(new Date(caseData[i][5]), "Asia/Bangkok", "dd/MM/yyyy HH:mm"),
      hivResult: summary.hiv.text, hivLevel: summary.hiv.level,
      syphResult: summary.syphilis.text, syphLevel: summary.syphilis.level,
      referralFor: getReferralForText(summary)
    };

    if (refRow) {
      item.referralId = refRow[0];
      item.destination = refRow[2] || "-";
      item.notes = refRow[3] || "";
      item.sender = nameOf(refRow[4]);
      item.referTime = refRow[5] ? Utilities.formatDate(new Date(refRow[5]), "Asia/Bangkok", "dd/MM/yyyy HH:mm") : "-";
      item.referralFor = refRow[6] || item.referralFor || "-";
      item.referDate = fmtDateCell(refRow[8]);
      item.appointmentDate = fmtDateCell(refRow[9]);
      item.contact = refRow[10] || "";
      item.followUpStatus = refRow[11] || REFERRAL_STATUS_DEFAULT;
      item.followUpDate = fmtDateCell(refRow[12]);
      item.followUpNotes = refRow[13] || "";
      item.updatedBy = refRow[14] ? nameOf(refRow[14]) : "";
      referred.push(item);
    } else {
      pending.push(item);
    }
  }
  return { success: true, data: { pending: pending, referred: referred } };
}

/**
 * ฟังก์ชันสำหรับสร้างหรือดึง Lab No. เดิมของเคส
 */
function getOrCreateLabNo(caseId, userInfo) {
  let labOrderSheet = ensureSheetHeaders("LabOrders", SHEET_HEADERS["LabOrders"]);
  const oData = labOrderSheet.getDataRange().getValues();
  for (let i = 1; i < oData.length; i++) {
    if (oData[i][1] === caseId) {
      return oData[i][2]; 
    }
  }
  
  const dateStr = Utilities.formatDate(new Date(), "Asia/Bangkok", "yyMMdd");
  const prefix = "LAB-" + dateStr + "-";
  let lastRunning = 0;
  for (let i = 1; i < oData.length; i++) {
    let lNo = String(oData[i][2]);
    if (lNo.startsWith(prefix)) {
      let num = parseInt(lNo.replace(prefix, ""), 10);
      if (!isNaN(num) && num > lastRunning) lastRunning = num;
    }
  }
  const nextRunning = String(lastRunning + 1).padStart(4, '0');
  const labNo = prefix + nextRunning;
  const orderId = "ORD-" + new Date().getTime();
  
  let operatorName = userInfo ? (userInfo.fullName || userInfo.username) : "Unknown";
  
  labOrderSheet.appendRow([orderId, caseId, labNo, operatorName, new Date()]);
  return labNo;
}

function getBloodQueue(userInfo) {
  const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
  const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
  const caseData = caseSheet.getDataRange().getValues();
  const patientData = patientSheet.getDataRange().getValues();
  const visitCounts = getVisitCountsMap(caseData);
  
  let cnsData = [];
  const cnsSheet = ensureSheetHeaders("Counseling", SHEET_HEADERS["Counseling"]);
  if (cnsSheet.getLastRow() > 0) {
    cnsData = cnsSheet.getDataRange().getValues();
  }
  
  let queue = [];
  let now = new Date(); 
  
  for (let i = 1; i < caseData.length; i++) {
    let status = String(caseData[i][4] || "");
    if ((status === "WAITING_BLOOD" || status.includes("Waiting-Blood Draw") || status.includes("รอเจาะเลือด")) && String(caseData[i][8]) !== "TRUE") {
      let p = patientData.find(row => row[0] === caseData[i][1]);
      if (p) {
        let labNo = getOrCreateLabNo(caseData[i][0], userInfo);
        
        let testItems = "-";
        let cnsTime = new Date(caseData[i][5]); 
        
        for (let j = cnsData.length - 1; j >= 1; j--) {
           if (cnsData[j][1] === caseData[i][0]) {
              testItems = cnsData[j][8] || "-"; 
              cnsTime = new Date(cnsData[j][10]);
              break;
           }
        }

        let diffMs = Math.max(0, now - cnsTime);
        let diffMins = Math.floor(diffMs / 60000);
        let hours = Math.floor(diffMins / 60);
        let mins = diffMins % 60;
        let elapsedTime = hours > 0 ? `${hours} ชม. ${mins} นาที` : `${mins} นาที`;

        queue.push({
          caseId: caseData[i][0], 
          patientId: p[0], 
          uic: p[9], 
          labNo: labNo, 
          fullName: String(p[2] || "") + String(p[3] || "") + " " + String(p[4] || ""), 
          serviceType: caseData[i][3],
          testItems: testItems, 
          elapsedTime: elapsedTime, 
          regTime: Utilities.formatDate(new Date(caseData[i][5]), "Asia/Bangkok", "dd/MM/yyyy HH:mm"),
          patientType: getPatientTypeHtml(visitCounts[p[0]] || 1)
        });
      }
    }
  }
  return { success: true, data: queue };
}

function startBloodDraw(caseId, userInfo) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const cData = caseSheet.getDataRange().getValues();
    for (let i = 1; i < cData.length; i++) {
      if (cData[i][0] === caseId && String(cData[i][8]) !== "TRUE") {
        caseSheet.getRange(i + 1, 5).setValue("กำลังเจาะเลือด (Blood Drawing)");
        caseSheet.getRange(i + 1, 10).setValue(userInfo ? userInfo.username : "Unknown");
        break;
      }
    }
    lock.releaseLock();
    return { success: true };
  } catch(e) {
    return { success: false, message: e.message };
  }
}

function saveBloodDraw(formData, userInfo) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);

    let bloodSheet = ensureSheetHeaders("BloodCollection", SHEET_HEADERS["BloodCollection"]);
    const cnsSheet = ensureSheetHeaders("Counseling", SHEET_HEADERS["Counseling"]);
    
    let cnsData = [];
    if (cnsSheet.getLastRow() > 0) {
      cnsData = cnsSheet.getDataRange().getValues();
    }
    
    let cnsTime = new Date();
    for (let j = cnsData.length - 1; j >= 1; j--) {
       if (cnsData[j][1] === formData.caseId) {
          cnsTime = new Date(cnsData[j][10]);
          break;
       }
    }

    let now = new Date();
    let diffMs = Math.max(0, now - cnsTime);
    let diffMins = Math.floor(diffMs / 60000);
    let hours = Math.floor(diffMins / 60);
    let mins = diffMins % 60;
    let phlebotomyTime = hours > 0 ? `${hours} ชม. ${mins} นาที` : `${mins} นาที`;

    const bloodDrawId = "BLD-" + now.getTime();
    bloodSheet.appendRow([
      bloodDrawId, 
      formData.caseId, 
      formData.tubeBarcodes, 
      userInfo.username, 
      formData.notes, 
      now, 
      phlebotomyTime 
    ]);
    
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const cData = caseSheet.getDataRange().getValues();
    for (let i = 1; i < cData.length; i++) {
      if (cData[i][0] === formData.caseId && String(cData[i][8]) !== "TRUE") {
        caseSheet.getRange(i + 1, 5).setValue("รอรับสิ่งส่งตรวจ (Sample Pending)");
        caseSheet.getRange(i + 1, 10).setValue(userInfo.username);
        break;
      }
    }
    
    try { writeAuditLog(userInfo.username, userInfo.role, "UPDATE", "BloodDraw", formData.caseId, "Completed blood draw"); } catch(e){}
    
    lock.releaseLock();
    return { success: true, message: "บันทึกข้อมูลการเจาะเลือดสำเร็จ" };

  } catch (e) {
    return { success: false, message: "Error: " + e.message };
  }
}

function getLabTasks() {
  const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
  const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
  const caseData = caseSheet.getDataRange().getValues();
  const patientData = patientSheet.getDataRange().getValues();
  const visitCounts = getVisitCountsMap(caseData);
  
  let labOrders = [];
  const labOrderSheet = ensureSheetHeaders("LabOrders", SHEET_HEADERS["LabOrders"]);
  if (labOrderSheet.getLastRow() > 0) labOrders = labOrderSheet.getDataRange().getValues();

  let bloodData = [];
  const bloodSheet = ensureSheetHeaders("BloodCollection", SHEET_HEADERS["BloodCollection"]);
  if (bloodSheet.getLastRow() > 0) bloodData = bloodSheet.getDataRange().getValues();
  
  let cnsData = [];
  const cnsSheet = ensureSheetHeaders("Counseling", SHEET_HEADERS["Counseling"]);
  if (cnsSheet.getLastRow() > 0) cnsData = cnsSheet.getDataRange().getValues();
  
  let waitingReceive = [];
  let waitingResult = [];
  let now = new Date(); 
  
  for (let i = 1; i < caseData.length; i++) {
    let status = String(caseData[i][4] || "");
    if (String(caseData[i][8]) !== "TRUE" && (status === "WAITING_LAB" || status === "RECEIVED_BY_LAB" || status === "Blood draw" || status.includes("Sample Pending") || status.includes("รอรับสิ่งส่งตรวจ") || status.includes("Lab Testing") || status.includes("กำลังตรวจวิเคราะห์") || status.includes("Blood Drawing") || status.includes("กำลังเจาะเลือด"))) {
      let p = patientData.find(row => row[0] === caseData[i][1]);
      if (p) {
        let order = labOrders.find(row => row[1] === caseData[i][0]);
        let labNo = order ? order[2] : "-"; 
        
        let receiveTime = order && order[4] ? new Date(order[4]) : new Date(caseData[i][5]);
        let bRow = bloodData.find(row => row[1] === caseData[i][0]);
        let drawTime = bRow && bRow[5] ? new Date(bRow[5]) : new Date(caseData[i][5]);

        let testItems = "-";
        for (let j = cnsData.length - 1; j >= 1; j--) {
           if (cnsData[j][1] === caseData[i][0]) {
              testItems = cnsData[j][8] || "-"; 
              break;
           }
        }
        
        let startTime = (status === "WAITING_LAB" || status.includes("Sample Pending") || status.includes("รอรับสิ่งส่งตรวจ")) ? drawTime : receiveTime;
        let diffMs = Math.max(0, now - startTime);
        let diffMins = Math.floor(diffMs / 60000);
        let hours = Math.floor(diffMins / 60);
        let mins = diffMins % 60;
        let elapsedTime = hours > 0 ? `${hours} ชม. ${mins} นาที` : `${mins} นาที`;
        
        let task = {
          caseId: caseData[i][0], patientId: p[0], uic: p[9],
          fullName: p[2] + p[3] + " " + p[4], serviceType: caseData[i][3], status: status, labNo: labNo,
          testItems: testItems, 
          regTime: Utilities.formatDate(new Date(caseData[i][5]), "Asia/Bangkok", "dd/MM/yyyy HH:mm"), 
          elapsedTime: elapsedTime, 
          patientType: getPatientTypeHtml(visitCounts[p[0]] || 1)
        };
        
        if (status === "WAITING_LAB" || status.includes("Sample Pending") || status.includes("รอรับสิ่งส่งตรวจ")) waitingReceive.push(task);
        else waitingResult.push(task);
      }
    }
  }
  return { success: true, data: { waitingReceive: waitingReceive, waitingResult: waitingResult } };
}

function getPatientByCitizenId(citizenId) {
  if(!citizenId || citizenId.length !== 13) return {success:false};
  const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
  const pData = patientSheet.getDataRange().getValues();
  
  let inputCitizenId = String(citizenId).trim();

  for(let i=1; i<pData.length; i++) {
     let dbCitizenId = String(pData[i][5] || "").trim();
     
     if(dbCitizenId === inputCitizenId) {
        let d = pData[i];
        let dob = d[6];
        let dobFormatted = "";
        if (dob) {
          let dt = new Date(dob);
          dobFormatted = `${String(dt.getDate()).padStart(2,'0')}/${String(dt.getMonth()+1).padStart(2,'0')}/${dt.getFullYear()+543}`;
        }
        return {
           success: true,
           data: {
             prefix: d[2], firstName: d[3], lastName: d[4], citizenId: d[5],
             birthDate: dobFormatted, age: d[7], phone: d[8], uic: d[9],
             careRight: d[10], targetGroup: d[11], occupation: d[12],
             hormone: d[13], serviceType: d[14], address: d[15], notes: d[16]
           }
        };
     }
  }
  return {success: false};
}

/**
 * ฟังก์ชันสำหรับดึงประวัติการมารับบริการและผลตรวจย้อนหลังของผู้ป่วย
 */
function getPatientHistory(patientId) {
  try {
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
    const cData = caseSheet.getDataRange().getValues();
    const pData = patientSheet.getDataRange().getValues(); 
    
    let rData = [];
    const labSheet = ensureSheetHeaders("LabResults", SHEET_HEADERS["LabResults"]);
    if(labSheet.getLastRow() > 0) rData = labSheet.getDataRange().getValues();

    let oData = [];
    const orderSheet = ensureSheetHeaders("LabOrders", SHEET_HEADERS["LabOrders"]);
    if(orderSheet.getLastRow() > 0) oData = orderSheet.getDataRange().getValues();
    
    let patientRow = pData.find(row => row[0] === patientId);
    if (!patientRow) return { success: false, message: "ไม่พบข้อมูลผู้รับบริการ" };

    let patientNotes = patientRow[16] || "-"; 
    let uic = patientRow[9] || "-";
    let fullName = String(patientRow[2] || "") + String(patientRow[3] || "") + " " + String(patientRow[4] || "");
    let citizenId = String(patientRow[5] || "-").replace(/'/g, "");
    let sex = patientRow[11] || "-";

    let history = [];
    for(let i = 1; i < cData.length; i++) {
       if(cData[i][1] === patientId && String(cData[i][8]) !== "TRUE") {
          let caseId = cData[i][0];
          let regDate = Utilities.formatDate(new Date(cData[i][5]), "Asia/Bangkok", "dd/MM/yyyy HH:mm");
          let service = cData[i][3];
          
          let caseRows = rData.filter(r => r[2] === caseId);
          let hiv = "รอผล";
          let syphilis = "รอผล";

          if (caseRows.length > 0) {
            let hivDetail = caseRows.find(d => String(d[11]).toLowerCase().includes('hiv'));
            let syphDetail = caseRows.find(d => String(d[11]).toLowerCase().includes('syphilis') || String(d[11]).toLowerCase().includes('vdrl'));
            if (hivDetail) hiv = hivDetail[13];
            else if (caseRows[0][5]) hiv = caseRows[0][5];

            if (syphDetail) syphilis = syphDetail[13];
            else if (caseRows[0][7]) syphilis = caseRows[0][7];
          }

          let order = oData.find(o => o[1] === caseId);
          let labNo = order ? order[2] : "-";
          
          history.push({ 
            labNo: labNo, 
            date: regDate, 
            service: service, 
            hiv: hiv, 
            syphilis: syphilis, 
            notes: patientNotes 
          });
       }
    }
    history.reverse();
    
    return {
      success: true, 
      patient: { uic: uic, fullName: fullName, citizenId: citizenId, sex: sex },
      data: history
    };
  } catch(e) {
    return { success: false, message: e.message };
  }
}

function receiveSpecimen(caseId, userInfo) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    
    let labOrderSheet = ensureSheetHeaders("LabOrders", SHEET_HEADERS["LabOrders"]);
    let bloodSheet = ensureSheetHeaders("BloodCollection", SHEET_HEADERS["BloodCollection"]);
    
    let drawTime = new Date();
    if (bloodSheet.getLastRow() > 0) {
      let bData = bloodSheet.getDataRange().getValues();
      let bRow = bData.find(row => row[1] === caseId);
      if (bRow && bRow[5]) drawTime = new Date(bRow[5]);
    }

    let now = new Date();
    let diffMs = Math.max(0, now - drawTime);
    let diffMins = Math.floor(diffMs / 60000);
    let hours = Math.floor(diffMins / 60);
    let mins = diffMins % 60;
    let waitReceiveTime = hours > 0 ? `${hours} ชม. ${mins} นาที` : `${mins} นาที`;
    
    let oData = labOrderSheet.getDataRange().getValues();
    let foundIndex = -1;
    let labNo = "";

    for (let i = 1; i < oData.length; i++) {
      if (oData[i][1] === caseId) {
        foundIndex = i + 1;
        labNo = oData[i][2];
        break;
      }
    }

    let operatorName = userInfo ? (userInfo.fullName || userInfo.username) : "Unknown";

    if (foundIndex !== -1) {
      labOrderSheet.getRange(foundIndex, 4).setValue(operatorName);
      labOrderSheet.getRange(foundIndex, 5).setValue(now);
      labOrderSheet.getRange(foundIndex, 6).setValue(waitReceiveTime);
    } else {
      const dateStr = Utilities.formatDate(now, "Asia/Bangkok", "yyMMdd");
      const prefix = "LAB-" + dateStr + "-";
      let lastRunning = 0;
      for (let i = 1; i < oData.length; i++) {
        let lNo = String(oData[i][2]);
        if (lNo.startsWith(prefix)) {
          let num = parseInt(lNo.replace(prefix, ""), 10);
          if (!isNaN(num) && num > lastRunning) lastRunning = num;
        }
      }
      labNo = prefix + String(lastRunning + 1).padStart(4, '0');
      const orderId = "ORD-" + now.getTime();
      labOrderSheet.appendRow([orderId, caseId, labNo, operatorName, now, waitReceiveTime]);
    }
    
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const cData = caseSheet.getDataRange().getValues();
    for (let i = 1; i < cData.length; i++) {
      if (cData[i][0] === caseId && String(cData[i][8]) !== "TRUE") {
        caseSheet.getRange(i + 1, 5).setValue("กำลังตรวจวิเคราะห์ (Lab Testing)");
        caseSheet.getRange(i + 1, 10).setValue(operatorName);
        break;
      }
    }
    
    lock.releaseLock();
    return { success: true, message: "รับสิ่งส่งตรวจสำเร็จ", data: { labNo: labNo } };
  } catch (e) {
    return { success: false, message: "Error: " + e.message };
  }
}

function saveLabResult(formData, userInfo) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    const resultSheet = ensureSheetHeaders("LabResults", SHEET_HEADERS["LabResults"]);
    let rData = resultSheet.getDataRange().getValues();
    
    let existingRows = [];
    let isPreviouslyDraft = false;

    for (let i = 1; i < rData.length; i++) {
      if (rData[i][2] === formData.caseId) {
        existingRows.push(i + 1);
        if (rData[i][18] === "TRUE" || rData[i][18] === true) {
          isPreviouslyDraft = true;
        }
      }
    }

    if (existingRows.length > 0 && !isPreviouslyDraft && !formData.isDraft) {
      lock.releaseLock();
      return { success: false, message: "Case นี้มีผลตรวจถูกส่งเข้าระบบเรียบร้อยแล้ว ไม่สามารถบันทึกซ้ำได้" };
    }

    let existingResultId = existingRows.length > 0 ? rData[existingRows[0] - 1][0] : "";
    const resultId = existingResultId || ("RES-" + new Date().getTime());
    let legacyData = { hivMethod: "Not done", hivResult: "Not done", hivInterp: "-", syphResult: "Not Done", cd4Count: "", cd4Percent: "" };
    
    formData.results.forEach(r => {
      let tName = String(r.testName).toLowerCase();
      if (tName.includes("hiv") || tName.includes("bioline") || tName.includes("determine") || tName.includes("colloidal")) {
        legacyData.hivMethod = r.testKit || r.testName;
        legacyData.hivResult = r.result;
        legacyData.hivInterp = r.interp || "-";
      }
      if (tName.includes("syphilis") || tName.includes("vdrl") || tName.includes("rpr") || tName.includes("tp")) {
        legacyData.syphResult = r.result;
      }
      if (tName.includes("cd4 absolute") || tName === "cd4 count" || tName.includes("cd4_count")) {
        legacyData.cd4Count = r.result;
      }
      if (tName.includes("%cd4") || tName === "cd4 percent" || tName.includes("cd4_percent")) {
        legacyData.cd4Percent = r.result;
      }
    });

    let isDraftFlag = formData.isDraft ? "TRUE" : "FALSE";
    let now = new Date();
    let operatorName = userInfo ? (userInfo.fullName || userInfo.username) : "Unknown";

    for (let i = rData.length - 1; i >= 1; i--) {
      if (rData[i][2] === formData.caseId) {
        resultSheet.deleteRow(i + 1);
      }
    }

    formData.results.forEach((r, idx) => {
      let detailId = "DTL-" + now.getTime() + "-" + idx;
      resultSheet.appendRow([
        resultId,             // 0: ResultID
        detailId,             // 1: DetailID
        formData.caseId,      // 2: CaseID
        formData.labNo,       // 3: LabNo
        legacyData.hivMethod, // 4: HIV_Method
        legacyData.hivResult, // 5: HIV_Result
        legacyData.hivInterp, // 6: HIV_Interpretation
        legacyData.syphResult,// 7: Syphilis_Result
        legacyData.cd4Count,  // 8: CD4_Count
        legacyData.cd4Percent,// 9: CD4_Percent
        r.testId,             // 10: TestID
        r.testName,           // 11: TestName
        r.testKit,            // 12: TestKit
        r.result,             // 13: Result
        r.interp,             // 14: Interpretation
        formData.remarks,     // 15: Remarks
        operatorName,         // 16: TestedBy
        now,                  // 17: TestTime
        isDraftFlag,          // 18: IsDraft
        "",                   // 19: EditRemark
        "FALSE"               // 20: IsEdited
      ]);
    });
    
    if (!formData.isDraft) {
      const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
      const cData = caseSheet.getDataRange().getValues();
      for (let i = 1; i < cData.length; i++) {
        if (cData[i][0] === formData.caseId && String(cData[i][8]) !== "TRUE") {
          caseSheet.getRange(i + 1, 5).setValue("รายงานผลแล้ว (Reported)");
          caseSheet.getRange(i + 1, 10).setValue(operatorName);
          break;
        }
      }
      sendLineNotify(`\n🧪 มีผล Lab รอการอนุมัติ\nLab No: ${formData.labNo}\nผู้ลงผล: ${operatorName}`);
      writeAuditLog(userInfo.username, userInfo.role, "CREATE", "LabResult", formData.caseId, "Entered laboratory results");
    } else {
      writeAuditLog(userInfo.username, userInfo.role, "CREATE_DRAFT", "LabResult", formData.caseId, "Saved draft laboratory results");
    }

    lock.releaseLock();
    return { success: true, message: formData.isDraft ? "บันทึกแบบร่างสำเร็จ" : "บันทึกผลการตรวจสำเร็จ" };
  } catch (e) {
    return { success: false, message: "Error: " + e.message };
  }
}

function submitLabResults(payload) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const resultSheet = ensureSheetHeaders("LabResults", SHEET_HEADERS["LabResults"]);
    const orderSheet = ensureSheetHeaders("LabOrders", SHEET_HEADERS["LabOrders"]);
    const timestamp = new Date();
    
    let oData = orderSheet.getDataRange().getValues();
    let oRow = oData.find(r => r[1] === payload.caseId);
    let currentLabNo = oRow ? oRow[2] : (payload.labNo || "");

    let statusToSave = payload.isDraft ? "Draft" : "Reported";
    
    let rData = resultSheet.getDataRange().getValues();
    let oldResults = {};
    for (let i = 1; i < rData.length; i++) {
      if (rData[i][2] === payload.caseId && rData[i][11]) {
        let key = rData[i][11] + "|" + (rData[i][12] || "-"); 
        oldResults[key] = String(rData[i][13]).trim(); 
      }
    }

    let changes = [];
    let newResultsMap = {};

    payload.tests.forEach(test => {
      let key = test.testName + "|" + (test.testKit || "-");
      newResultsMap[key] = String(test.result).trim();

      if (oldResults.hasOwnProperty(key)) {
        if (oldResults[key] !== newResultsMap[key]) {
          changes.push(`${test.testName}: ${oldResults[key]} ➔ ${newResultsMap[key]}`);
        }
      } else {
        changes.push(`เพิ่ม ${test.testName} (${newResultsMap[key]})`);
      }
    });

    for (let key in oldResults) {
      if (!newResultsMap.hasOwnProperty(key)) {
        let tName = key.split("|")[0];
        changes.push(`ลบ ${tName}`);
      }
    }
    
    let changeText = changes.length > 0 ? changes.join(", ") : "บันทึกซ้ำโดยไม่เปลี่ยนค่า";

    let existingRows = [];
    for (let i = 1; i < rData.length; i++) {
      if (rData[i][2] === payload.caseId) {
        existingRows.push(i + 1);
      }
    }

    let isEdited = false;
    let editRemark = "";
    let timeStr = Utilities.formatDate(timestamp, "Asia/Bangkok", "dd/MM/yyyy HH:mm");

    if (existingRows.length > 0) {
      let existingStatus = rData[existingRows[0] - 1][18];
      
      if (existingStatus === "Reported" && !payload.isDraft) {
         isEdited = true;
         let oldRemark = rData[existingRows[0] - 1][19] || ""; 
         editRemark = `${oldRemark}<br>[${timeStr} โดย ${payload.reporterName}] แก้ไข: ${changeText}`.replace(/^<br>/, '');
      } else {
         editRemark = rData[existingRows[0] - 1][19] || "";
      }

      for (let i = rData.length - 1; i >= 1; i--) {
        if (rData[i][2] === payload.caseId) {
          resultSheet.deleteRow(i + 1);
        }
      }
    }

    let resultId = existingRows.length > 0 ? rData[existingRows[0] - 1][0] : ("RES-" + timestamp.getTime());

    payload.tests.forEach((test, idx) => {
      let detailId = "DTL-" + timestamp.getTime() + "-" + idx;
      let newRow = [
        resultId,             // 0: ResultID
        detailId,             // 1: DetailID
        payload.caseId,       // 2: CaseID
        currentLabNo,         // 3: LabNo
        "", "", "", "", "", "",// 4-9: legacy fields
        test.testId,          // 10: TestID
        test.testName,        // 11: TestName
        test.testKit,         // 12: TestKit
        test.result,          // 13: Result
        test.interp,          // 14: Interpretation
        payload.labNote,      // 15: Remarks
        payload.reporterName, // 16: TestedBy
        timestamp,            // 17: TestTime
        statusToSave,         // 18: IsDraft / Status
        editRemark,           // 19: EditRemark
        isEdited ? "TRUE" : "FALSE" // 20: IsEdited
      ];
      resultSheet.appendRow(newRow);
    });

    if (!payload.isDraft) {
      const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
      const cData = caseSheet.getDataRange().getValues();
      for (let i = 1; i < cData.length; i++) {
        if (cData[i][0] === payload.caseId && String(cData[i][8]) !== "TRUE") {
          caseSheet.getRange(i + 1, 5).setValue("รายงานผลแล้ว (Reported)");
          caseSheet.getRange(i + 1, 10).setValue(payload.reporterName);
          break;
        }
      }
    }

    return { success: true };
  } catch (error) {
    return { success: false, message: error.toString() };
  }
}

function getApproveQueue() {
  const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
  const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
  const caseData = caseSheet.getDataRange().getValues();
  const patientData = patientSheet.getDataRange().getValues();
  const visitCounts = getVisitCountsMap(caseData);
  
  let labResults = [];
  const resultSheet = ensureSheetHeaders("LabResults", SHEET_HEADERS["LabResults"]);
  if (resultSheet.getLastRow() > 0) {
    labResults = resultSheet.getDataRange().getValues();
  }

  let labOrders = [];
  const orderSheet = ensureSheetHeaders("LabOrders", SHEET_HEADERS["LabOrders"]);
  if (orderSheet.getLastRow() > 0) {
    labOrders = orderSheet.getDataRange().getValues();
  }

  let cnsData = [];
  const cnsSheet = ensureSheetHeaders("Counseling", SHEET_HEADERS["Counseling"]);
  if (cnsSheet.getLastRow() > 0) {
    cnsData = cnsSheet.getDataRange().getValues();
  }

  let queue = [];
  let processedCases = new Set();
  
  for (let i = 1; i < caseData.length; i++) {
    let status = String(caseData[i][4] || "");
    if ((status === "REPORTED" || status.includes("REPORTED") || status.includes("Reported") || status.includes("รายงานผลแล้ว")) && String(caseData[i][8]) !== "TRUE") {
      let caseId = caseData[i][0];
      if (processedCases.has(caseId)) continue;
      processedCases.add(caseId);

      let p = patientData.find(row => row[0] === caseData[i][1]);
      let rRows = labResults.filter(row => row[2] === caseId); 
      
      if (p && rRows.length > 0) {
        let r = rRows[0];
        let order = labOrders.find(row => row[1] === caseId);
        let labNo = (order && order[2]) ? order[2] : (r[3] || "-");

        let testItems = rRows.filter(row => row[11]).map(row => row[11]).join(', ') || "-";

        let isEditedFlag = (r[20] === true || r[20] === "TRUE");

        queue.push({
          caseId: caseId,
          patientId: p[0],
          labNo: labNo,
          uic: p[9],
          fullName: p[2] + p[3] + " " + p[4],
          serviceType: caseData[i][3], 
          testItems: testItems,        
          regTime: Utilities.formatDate(new Date(caseData[i][5]), "Asia/Bangkok", "dd/MM/yyyy HH:mm"), 
          reportTime: r[17] ? new Date(r[17]).getTime() : new Date().getTime(), 
          reportedBy: r[16],
          isEdited: isEditedFlag, 
          patientType: getPatientTypeHtml(visitCounts[p[0]] || 1)
        });
      }
    }
  }
  return { success: true, data: queue };
}

function submitApproveResult(caseId, userInfo) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    const resultSheet = ensureSheetHeaders("LabResults", SHEET_HEADERS["LabResults"]);
    const rData = resultSheet.getDataRange().getValues();
    
    let reportTime = null;
    let labNo = "";
    let reportedBy = "";
    let isEditedFlag = false; 
    
    let caseRows = rData.filter(row => row[2] === caseId);
    if (caseRows.length > 0) {
      labNo = caseRows[0][3];
      reportedBy = caseRows[0][16];
      reportTime = caseRows[0][17] ? new Date(caseRows[0][17]).getTime() : null;
      isEditedFlag = (caseRows[0][20] === true || caseRows[0][20] === "TRUE"); 
    }
    
    if (!reportTime) throw new Error("ไม่พบข้อมูลการลงผลของ Case นี้");
    
    const now = new Date().getTime();
    const diffMinutes = (now - reportTime) / (1000 * 60);
    
    if (diffMinutes < 5 && !isEditedFlag) {
      lock.releaseLock();
      return { success: false, message: "ยังไม่ครบ 5 นาที ไม่สามารถอนุมัติได้ (ตรวจสอบโดย Server)" };
    }
    
    let reportSheet = ensureSheetHeaders("Reports", SHEET_HEADERS["Reports"]);
    let userSheet = ensureSheetHeaders("Users", SHEET_HEADERS["Users"]);
    let uData = userSheet.getDataRange().getValues();
    
    let reportedFullName = reportedBy;
    let approvedFullName = userInfo ? (userInfo.fullName || userInfo.username) : "Unknown";
    let inputApproveUser = userInfo ? String(userInfo.username || "").trim() : "";

    for (let u = 1; u < uData.length; u++) {
       let dbUsername = String(uData[u][1] || "").trim();
       let dbFullName = String(uData[u][3] || "").trim();
       
       if (dbUsername === String(reportedBy).trim()) {
          reportedFullName = dbFullName || reportedBy;
       }
       if (dbUsername === inputApproveUser) {
          approvedFullName = dbFullName || approvedFullName;
       }
    }

    const reportId = "RPT-" + new Date().getTime();
    reportSheet.appendRow([
      reportId, caseId, reportedFullName, new Date(reportTime), 
      approvedFullName, new Date(), 
      "", "", "", "" 
    ]);
    
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const cData = caseSheet.getDataRange().getValues();
    for (let i = 1; i < cData.length; i++) {
      if (cData[i][0] === caseId && String(cData[i][8]) !== "TRUE") {
        caseSheet.getRange(i + 1, 5).setValue("อนุมัติผลแล้ว (Approved)");
        caseSheet.getRange(i + 1, 10).setValue(userInfo ? userInfo.username : "Unknown");
        break;
      }
    }
    
    sendLineNotify(`\n✅ อนุมัติผล Lab เรียบร้อย\nLab No: ${labNo}\nผู้อนุมัติ: ${userInfo ? userInfo.username : "Unknown"}\n(สามารถพิมพ์ PDF ได้แล้ว)`);

    lock.releaseLock();
    return { success: true, message: "อนุมัติผลเรียบร้อยแล้ว" };
  } catch (e) {
    return { success: false, message: "Error: " + e.message };
  }
}

function getCaseDetailForApprove(caseId) {
  try {
    const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const resultSheet = ensureSheetHeaders("LabResults", SHEET_HEADERS["LabResults"]);
    const pData = patientSheet.getDataRange().getValues();
    const cData = caseSheet.getDataRange().getValues();
    const rData = resultSheet.getDataRange().getValues();

    let result = {};

    let caseRow = cData.find(row => row[0] === caseId && String(row[8]) !== "TRUE");
    if (!caseRow) return { success: false, message: "ไม่พบข้อมูล Case" };
    let patientId = caseRow[1];

    let pRow = pData.find(row => row[0] === patientId);
    if (pRow) {
      result.patientName = pRow[2] + pRow[3] + " " + pRow[4];
      result.uic = pRow[9];
      result.citizenId = pRow[5]; 
      result.sex = pRow[11] || "-"; 
      result.age = pRow[7];
    }

    let caseRows = rData.filter(row => row[2] === caseId);
    if (caseRows.length > 0) {
      let rRow = caseRows[0];
      result.labNote = rRow[15];
      result.analysisDate = rRow[17] ? Utilities.formatDate(new Date(rRow[17]), "Asia/Bangkok", "dd/MM/yyyy HH:mm:ss") : "-";
      result.editRemark = rRow[19] || ""; 
      result.labNo = rRow[3] || "-";
    }

    let tests = [];
    rData.forEach(d => {
      if (d[2] === caseId && d[11]) {
        tests.push({
          testName: d[11],
          testKit: d[12],
          result: d[13],
          interp: d[14]
        });
      }
    });
    result.tests = tests;

    return { success: true, data: result };
  } catch(e) {
    return { success: false, message: "Error: " + e.message };
  }
}

function getApprovedForPDF() {
  const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
  const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
  const reportSheet = ensureSheetHeaders("Reports", SHEET_HEADERS["Reports"]);
  const caseData = caseSheet.getDataRange().getValues();
  const patientData = patientSheet.getDataRange().getValues();
  const reportData = reportSheet.getDataRange().getValues();
  
  let labResults = [];
  const resultSheet = ensureSheetHeaders("LabResults", SHEET_HEADERS["LabResults"]);
  if (resultSheet.getLastRow() > 0) labResults = resultSheet.getDataRange().getValues();
  
  let labOrders = [];
  const orderSheet = ensureSheetHeaders("LabOrders", SHEET_HEADERS["LabOrders"]);
  if (orderSheet.getLastRow() > 0) labOrders = orderSheet.getDataRange().getValues();
  
  let queue = [];
  let todayStr = Utilities.formatDate(new Date(), "Asia/Bangkok", "dd/MM/yyyy");
  
  for (let i = caseData.length - 1; i >= 1; i--) {
    let status = String(caseData[i][4] || "");
    
    if ((status === "APPROVED" || status === "PDF_GENERATED" || status === "รอแจ้งผล(Post-Counselling)" || status.includes("APPROVED") || status.includes("Approved") || status.includes("อนุมัติผลแล้ว") || status.includes("รอแจ้งผล") || status.includes("Post-Counselling")) && String(caseData[i][8]) !== "TRUE") {
      let caseId = caseData[i][0];
      let p = patientData.find(row => row[0] === caseData[i][1]);
      let r = reportData.find(row => row[1] === caseId);
      
      let order = labOrders.find(row => row[1] === caseId);
      let lrRows = labResults.filter(row => row[2] === caseId);
      let labNo = order ? order[2] : (lrRows.length > 0 ? lrRows[0][3] : "-");
      
      if (p && r) {
        let approveDateStr = Utilities.formatDate(new Date(r[5]), "Asia/Bangkok", "dd/MM/yyyy");
        
        if (approveDateStr === todayStr) {
          queue.push({
            caseId: caseId,
            labNo: labNo,
            uic: p[9],
            fullName: p[2] + p[3] + " " + p[4],
            approveTime: Utilities.formatDate(new Date(r[5]), "Asia/Bangkok", "dd/MM/yyyy HH:mm"),
            status: status,
            pdfUrl: r[6] || ""
          });
        }
      }
    }
  }
  return { success: true, data: queue };
}

function generatePDFReport(caseId) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const resultSheet = ensureSheetHeaders("LabResults", SHEET_HEADERS["LabResults"]);
    const reportSheet = ensureSheetHeaders("Reports", SHEET_HEADERS["Reports"]);
    
    const pData = patientSheet.getDataRange().getValues();
    const cData = caseSheet.getDataRange().getValues();
    const rData = resultSheet.getDataRange().getValues();
    const repData = reportSheet.getDataRange().getValues();
    
    let caseRow = cData.find(row => row[0] === caseId && String(row[8]) !== "TRUE");
    if (!caseRow) throw new Error("ไม่พบข้อมูล Case");
    
    let pRow = pData.find(row => row[0] === caseRow[1]);
    let caseRows = rData.filter(row => row[2] === caseId);
    let labRow = caseRows.length > 0 ? caseRows[0] : null;
    let repRow = repData.find(row => row[1] === caseId);
    
    if (!pRow || !repRow) throw new Error("ข้อมูลผู้ป่วยไม่ครบถ้วน ไม่สามารถสร้าง PDF ได้");
    
    let reportDate = Utilities.formatDate(new Date(repRow[3]), "Asia/Bangkok", "dd/MM/yyyy HH:mm");
    let approveDate = Utilities.formatDate(new Date(repRow[5]), "Asia/Bangkok", "dd/MM/yyyy HH:mm");
    
    let orderSheet = ensureSheetHeaders("LabOrders", SHEET_HEADERS["LabOrders"]);
    let labNo = labRow ? labRow[3] : "-";
    let analysisDateTime = "-";
    if (orderSheet.getLastRow() > 0) {
      let oData = orderSheet.getDataRange().getValues();
      let oRow = oData.find(row => row[1] === caseId);
      if (oRow) {
        labNo = oRow[2];
        if (oRow[4]) {
          analysisDateTime = Utilities.formatDate(new Date(oRow[4]), "Asia/Bangkok", "dd/MM/yyyy HH:mm");
        }
      }
    }

    let testConfigs = {};
    let testMasterSheet = ensureSheetHeaders("TestMaster", SHEET_HEADERS["TestMaster"]);
    if (testMasterSheet.getLastRow() > 0) {
      let tmData = testMasterSheet.getDataRange().getValues();
      for (let i = 1; i < tmData.length; i++) {
        let tName = tmData[i][1];
        let tKit = tmData[i][2];
        let refVal = tmData[i][9] || "-";
        let unitVal = tmData[i][8] || "";
        let fullRef = refVal + (unitVal ? " " + unitVal : "");
        
        testConfigs[tName + "|" + tKit] = fullRef;
        testConfigs[tName] = fullRef; 
      }
    }

    let testDetails = [];
    caseRows.forEach(d => {
      if (d[11]) {
        let tName = d[11];
        let tKit = d[12];
        let ref = testConfigs[tName + "|" + tKit] || testConfigs[tName] || "-";

        testDetails.push({
          testName: tName,
          testKit: tKit,
          result: d[13],
          interp: d[14],
          reference: ref
        });
      }
    });

    let groupedTests = {};
    testDetails.forEach(t => {
      if (!groupedTests[t.testName]) {
        groupedTests[t.testName] = { items: [], interp: '' };
      }
      groupedTests[t.testName].items.push(t);
      if (t.interp) groupedTests[t.testName].interp = t.interp;
    });

    let testsHtmlRows = '';
    for (let tName in groupedTests) {
      let group = groupedTests[tName];
      
      testsHtmlRows += `<tr><td colspan="5" style="padding-top: 15px; padding-bottom: 5px; font-weight: bold; font-size: 13px; color: #1e3a8a;">${tName}</td></tr>`;
      
      group.items.forEach(item => {
        let specimen = 'IC/EDTA Whole Blood or Plasma';
        if (tName.toUpperCase().includes('CD4') || item.testName.toUpperCase().includes('CD4')) {
            specimen = '**MFIC/EDTA Whole Blood';
        } else if (item.testKit && item.testKit.toUpperCase().includes('RPR')) {
            specimen = 'Flocculation/EDTA Plasma';
        }
        
        let kitLabel = (item.testKit && item.testKit !== '-') ? item.testKit : item.testName;
        
        let flag = '';
        if (tName.toUpperCase().includes('CD4')) {
            flag = 'N'; 
            if (item.interp && (item.interp.includes('Low') || item.interp.includes('L'))) flag = 'L';
            if (item.interp && (item.interp.includes('High') || item.interp.includes('H'))) flag = 'H';
        }

        testsHtmlRows += `
          <tr>
            <td style="padding: 4px 0 4px 15px;">${kitLabel}</td>
            <td style="padding: 4px 0; color: #666; font-size: 10px;">${specimen}</td>
            <td style="padding: 4px 0; font-weight: bold;">${item.result || '-'}</td>
            <td style="padding: 4px 0; text-align: center;">${flag}</td>
            <td style="padding: 4px 0; color: #333;">${item.reference || '-'}</td>
          </tr>
        `;
      });

      if (group.interp) {
        if (!tName.toUpperCase().includes('CD4')) {
           testsHtmlRows += `
             <tr>
               <td colspan="2" style="padding: 8px 0 8px 15px; font-weight: bold;">Interpretation of the ${tName} result</td>
               <td colspan="3" style="padding: 8px 0; font-weight: bold; color: #000;">${group.interp}</td>
             </tr>
           `;
        }
      }
    }

    let htmlTemplate = `
      <div style="font-family: 'Angsana New', serif; font-size: 16px; color: #111; line-height: 1.5; padding: 15px 30px;">
        <table style="width: 100%; height: 950px; border-collapse: collapse; border: none;">
          <tr>
            <td style="vertical-align: top; border: none; padding: 0;">
              <table style="width: 100%; border-collapse: collapse; margin-bottom: 15px;">
                <tr>
                  <td style="width: 80px; vertical-align: top; padding-top: 0;">
                    <img src="https://i.postimg.cc/ZnZBK2JR/logo.png" style="height: 65px; display: block;">
                  </td>
                  <td style="text-align: center; vertical-align: top; padding-top: 0;">
                    <h2 style="margin: 0; font-size: 20px; color: #1e3a8a;">คลินิกเทคนิคการแพทย์ซิสเตอร์ ระยอง</h2>
                    <p style="margin: 2px 0; font-size: 14px; color: #333;">ใบอนุญาตเลขที่ 21107000565<br>
                    139/23 ถนนราษฎร์บำรุง ตำบลเนินพระ อำเภอเมือง จังหวัดระยอง 21000 โทร. 092-589-4466</p>
                  </td>
                  <td style="width: 80px;"></td>
                </tr>
              </table>
              <table style="width: 100%; border-collapse: collapse; margin: 0 0 10px 0;">
                <tr>
                  <td style="border-top: 1.5px solid #000; padding: 0;"></td>
                </tr>
              </table>
              <div style="text-align: center; margin-bottom: 15px;">
                <h3 style="margin: 0; font-size: 18px; text-decoration: underline; display: inline-block;">ใบรายงานผล (Laboratory Report)</h3>
              </div>
              <table style="width: 100%; margin-bottom: 15px; border-collapse: collapse; font-size: 12px;">
                <tr>
                  <td style="width: 15%; font-weight: bold;">Patient's Name:</td>
                  <td style="width: 35%;">${pRow[2]}${pRow[3]} ${pRow[4]}</td>
                  <td style="width: 10%; font-weight: bold;">UIC:</td>
                  <td style="width: 40%;">${pRow[9]}</td>
                </tr>
                <tr>
                  <td style="font-weight: bold;">H.N./ID No.:</td>
                  <td>${pRow[5] || '-'}</td>
                  <td style="font-weight: bold;">Sex / Target:</td>
                  <td>${pRow[11] || '-'}</td>
                </tr>
                <tr>
                  <td style="font-weight: bold;">Analysis Date/Time:</td>
                  <td>${analysisDateTime}</td>
                  <td style="font-weight: bold;">Lab No.:</td>
                  <td>${labNo} &nbsp;&nbsp;&nbsp; <b>Age:</b> ${pRow[7]} ปี</td>
                </tr>
                <tr>
                  <td style="font-weight: bold;">Hospital/Clinic:</td>
                  <td colspan="3">คลินิกเทคนิคการแพทย์ซิสเตอร์ ระยอง</td>
                </tr>
              </table>
              <table style="width: 100%; border-collapse: collapse; text-align: left; font-size: 12px;">
                <tr style="border-top: 2px solid #000; border-bottom: 2px solid #000;">
                  <th style="padding: 8px 0 8px 15px; width: 30%;">Test</th>
                  <th style="padding: 8px 0; width: 25%;">Method/Specimen</th>
                  <th style="padding: 8px 0; width: 15%;">Result</th>
                  <th style="padding: 8px 0; width: 10%; text-align: center;">Flag</th>
                  <th style="padding: 8px 0; width: 20%;">Unit / Reference</th>
                </tr>
                ${testsHtmlRows || '<tr><td colspan="5" style="text-align:center; padding: 20px;">ไม่พบรายการผลตรวจ</td></tr>'}
              </table>
            </td>
          </tr>
          <tr>
            <td style="vertical-align: bottom; border: none; padding: 0; height: 220px;">
              <div style="font-size: 11px;">
                <p style="margin: 3px 0;"><b>Lab Note :</b> ${labRow ? (labRow[15] || '-') : '-'}</p>
                <p style="margin: 3px 0;"><b>Remark :</b> *IC = Immunochromatography, **MFIC = Multicolor fluorescent imaging cytometer *** L=Low, N = Normal range</p>
              </div>
              <div style="text-align: center; margin-top: 20px; font-weight: bold; font-size: 12px;">*** End of Report ***</div>
              <table style="width: 100%; border-collapse: collapse; margin: 0 0 10px 0;">
                <tr>
                  <td style="border-top: 1.5px solid #000; padding: 0;"></td>
                </tr>
              </table>
              <table style="width: 100%; margin-top: 25px; text-align: center; font-size: 12px;">
                <tr>
                  <td style="width: 50%;">
                    <p style="margin: 2px 0;">Reported by</p>
                    <br><br><br>
                    <div style="border-bottom: 1px dotted #000; width: 200px; margin: 0 auto 5px auto;"></div>
                    <p style="margin: 2px 0;">${repRow[2]}</p>
                    <p style="margin: 2px 0;">Date ${reportDate}</p>
                  </td>
                  <td style="width: 50%;">
                    <p style="margin: 2px 0;">Approved by</p>
                    <br><br><br>
                    <div style="border-bottom: 1px dotted #000; width: 200px; margin: 0 auto 5px auto;"></div>
                    <p style="margin: 2px 0;">${repRow[4]}</p> 
                    <p style="margin: 2px 0;">Date ${approveDate}</p>
                  </td>
                </tr>
              </table>
              <div style="text-align: right; margin-top: 25px; font-size: 10px;">หน้า 1 / 1</div>
            </td>
          </tr>
        </table>
      </div>
    `;
    
    let blob = Utilities.newBlob(htmlTemplate, MimeType.HTML).getAs(MimeType.PDF).setName("Report_" + labNo + ".pdf");
    
    let folders = DriveApp.getFoldersByName("HIS_Lab_Reports");
    let folder = folders.hasNext() ? folders.next() : DriveApp.getRootFolder().createFolder("HIS_Lab_Reports");
    
    let file = folder.createFile(blob);
    let fileUrl = file.getUrl();
    
    let repDataSheet = reportSheet.getDataRange().getValues();
    for(let i = 1; i < repDataSheet.length; i++){
      if(repDataSheet[i][1] === caseId){
        reportSheet.getRange(i + 1, 7).setValue(fileUrl);
        break;
      }
    }
    
    for(let i = 1; i < cData.length; i++){
      if(cData[i][0] === caseId && String(cData[i][8]) !== "TRUE"){
        caseSheet.getRange(i + 1, 5).setValue("รอแจ้งผล(Post-Counselling)");
        break;
      }
    }
    
    return { success: true, message: "สร้างไฟล์ PDF สำเร็จ", data: { url: fileUrl } };
  } catch (e) {
    return { success: false, message: "Error: " + e.message };
  }
}

function authorizeDrive() {
  DriveApp.createFile("test_permission.txt", "test");
  DriveApp.getRootFolder().createFolder("Test_Permission_Folder");
}

function getDashboardData(timeFilter, targetDateStr) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
    const caseData = caseSheet.getDataRange().getValues();
    const patientData = patientSheet.getDataRange().getValues();

    const bloodSheet = ss.getSheetByName("BloodCollection");
    const bloodData = (bloodSheet && bloodSheet.getLastRow() > 0) ? bloodSheet.getDataRange().getValues() : [];

    const orderSheet = ss.getSheetByName("LabOrders");
    const orderData = (orderSheet && orderSheet.getLastRow() > 0) ? orderSheet.getDataRange().getValues() : [];

    const labResSheet = ss.getSheetByName("LabResults");
    const labResData = (labResSheet && labResSheet.getLastRow() > 0) ? labResSheet.getDataRange().getValues() : [];

    const reportSheet = ss.getSheetByName("Reports");
    const reportData = (reportSheet && reportSheet.getLastRow() > 0) ? reportSheet.getDataRange().getValues() : [];

    const refSheet = ss.getSheetByName("Referrals");
    const refData = (refSheet && refSheet.getLastRow() > 0) ? refSheet.getDataRange().getValues() : [];

    let stats = {
      total: 0,
      registered: 0,
      counseling: 0,
      waitingBlood: 0,
      waitingLab: 0,
      reported: 0,
      approved: 0,
      completed: 0,
      prepPep: 0,
      referred: 0,
      pendingReferral: 0,
      positive: 0,
      services: { "ตรวจคัดกรองทั่วไป": 0, "ตรวจฮอร์โมน": 0, "ให้คำปรึกษา": 0 }
    };

    // 🟢 สรุปเคสผลบวก / รอส่งต่อ / ส่งต่อแล้ว
    let resByCase = {};
    for (let r = 1; r < labResData.length; r++) {
      let cid = labResData[r][2];
      if (!resByCase[cid]) resByCase[cid] = [null];
      resByCase[cid].push(labResData[r]);
    }
    let refCaseSet = {};
    for (let r = 1; r < refData.length; r++) refCaseSet[refData[r][1]] = refData[r];
    let liveCaseSet = {};
    for (let r = 1; r < caseData.length; r++) {
      if (String(caseData[r][8]) !== "TRUE") liveCaseSet[caseData[r][0]] = caseData[r];
    }

    let liveCases = [];
    const now = new Date();

    let targetDateObj = now;
    if (targetDateStr) {
      targetDateObj = new Date(targetDateStr);
    }

    let startDate = new Date();
    startDate.setHours(0,0,0,0); 
    if (timeFilter === 'weekly') {
      startDate.setDate(now.getDate() - now.getDay());
    } else if (timeFilter === 'monthly') {
      startDate.setDate(1);
    } else if (timeFilter === 'yearly') {
      startDate.setMonth(0, 1);
    }

    // เคสผลบวกที่อนุมัติแล้วแต่ยังไม่ส่งต่อ (นับทั้งหมด ไม่จำกัดช่วงเวลา เพราะเป็นงานค้าง)
    let approvedSet = {};
    for (let r = 1; r < reportData.length; r++) {
      let cid = reportData[r][1];
      approvedSet[cid] = true;
      if (!liveCaseSet[cid] || refCaseSet[cid]) continue;
      if (summarizeCaseResults(cid, resByCase[cid] || []).anyPositive) stats.pendingReferral++;
    }

    for (let i = 1; i < caseData.length; i++) {
      let isDeleted = String(caseData[i][8]);
      if (isDeleted === "TRUE") continue;

      let caseId = caseData[i][0];
      let regTime = new Date(caseData[i][5]);
      let status = String(caseData[i][4] || "");

      if (regTime >= startDate) {
        stats.total++;
        let serviceType = caseData[i][3];
        if (isPrepPurpose(caseData[i])) stats.prepPep++;
        if (refCaseSet[caseId]) stats.referred++;
        if (resByCase[caseId] && approvedSet[caseId] && summarizeCaseResults(caseId, resByCase[caseId]).anyPositive) stats.positive++;

        if (status.includes("REGISTERED") || status.includes("ลงทะเบียน")) stats.registered++;
        else if (status.includes("WAITING_BLOOD") || status.includes("Waiting-Blood Draw") || status.includes("รอเจาะเลือด")) stats.waitingBlood++;
        else if (status.includes("RECEIVED_BY_LAB") || status.includes("WAITING_LAB") || status.includes("Sample Pending") || status.includes("รอรับสิ่งส่งตรวจ")) stats.waitingLab++;
        else if (status.includes("REPORTED") || status.includes("Reported") || status.includes("รายงานผลแล้ว")) stats.reported++;
        else if (status.includes("APPROVED") || status.includes("PDF_GENERATED") || status.includes("Approved") || status.includes("อนุมัติผลแล้ว") || status.includes("รอแจ้งผล") || status.includes("Post-Counselling")) stats.approved++;
        else if (status.includes("COMPLETED") || status.includes("REFERRED") || status.includes("เสร็จสิ้น") || status.includes("ส่งต่อ")) stats.completed++;

        if (stats.services[serviceType] !== undefined) stats.services[serviceType]++;
        else stats.services[serviceType] = 1;
      }

      let isTargetDate = (regTime.getFullYear() === targetDateObj.getFullYear() &&
                          regTime.getMonth() === targetDateObj.getMonth() &&
                          regTime.getDate() === targetDateObj.getDate());

      if (isTargetDate) {
        let p = patientData.find(row => row[0] === caseData[i][1]);
        if (p) {
          let endTime = now;
          if ((status.includes("COMPLETED") || status.includes("REFERRED") || status.includes("เสร็จสิ้น") || status.includes("ส่งต่อ")) && caseData[i][10]) {
             let updateTime = new Date(caseData[i][10]);
             if (!isNaN(updateTime.getTime())) endTime = updateTime;
          }

          let diffMs = Math.max(0, endTime - regTime);
          let diffMins = Math.floor(diffMs / 60000);
          let hours = Math.floor(diffMins / 60);
          let mins = diffMins % 60;
          let timeElapsed = hours > 0 ? `${hours} ชม. ${mins} นาที` : `${mins} นาที`;

          if (status.includes("COMPLETED") || status.includes("REFERRED") || status.includes("เสร็จสิ้น") || status.includes("ส่งต่อ")) {
             timeElapsed = `✅ ${timeElapsed} (จบเคส)`;
          } else {
             timeElapsed = `⏳ ${timeElapsed}`;
          }

          let formattedRegTime = Utilities.formatDate(regTime, "Asia/Bangkok", "dd/MM/yyyy HH:mm");

          let operator = "-";
          let assignedCounselor = String(caseData[i][7] || "").trim();
          let completedBy = String(caseData[i][9] || "").trim();

          if (status.includes("REGISTERED") || status.includes("ลงทะเบียน")) {
            operator = assignedCounselor ? getFullNameByUsername(assignedCounselor) : (completedBy ? getFullNameByUsername(completedBy) : "(รอผู้ให้คำปรึกษาเรียกคิว)");
          } else if (status.includes("Pre-Counselling") || status.includes("กำลังให้คำปรึกษา")) {
            operator = completedBy ? getFullNameByUsername(completedBy) : (assignedCounselor ? getFullNameByUsername(assignedCounselor) : "-");
          } else if (status.includes("Waiting-Blood Draw") || status.includes("WAITING_BLOOD") || status.includes("รอเจาะเลือด") || status.includes("Blood Drawing") || status.includes("กำลังเจาะเลือด") || status.includes("Blood draw")) {
            let bRow = bloodData.find(r => r[1] === caseId);
            operator = (bRow && bRow[3]) ? getFullNameByUsername(bRow[3]) : (completedBy ? getFullNameByUsername(completedBy) : (assignedCounselor ? getFullNameByUsername(assignedCounselor) : "-"));
          } else if (status.includes("WAITING_LAB") || status.includes("RECEIVED_BY_LAB") || status.includes("Sample Pending") || status.includes("รอรับสิ่งส่งตรวจ") || status.includes("Lab Testing") || status.includes("กำลังตรวจวิเคราะห์")) {
            let oRow = orderData.find(r => r[1] === caseId);
            operator = (oRow && oRow[3]) ? getFullNameByUsername(oRow[3]) : (completedBy ? getFullNameByUsername(completedBy) : "(รอรับสิ่งส่งตรวจ)");
          } else if (status.includes("REPORTED") || status.includes("Reported") || status.includes("รายงานผลแล้ว")) {
            let rRow = labResData.find(r => r[2] === caseId);
            operator = (rRow && rRow[16]) ? getFullNameByUsername(rRow[16]) : (completedBy ? getFullNameByUsername(completedBy) : "-");
          } else if (status.includes("APPROVED") || status.includes("PDF_GENERATED") || status.includes("Approved") || status.includes("อนุมัติผลแล้ว") || status.includes("รอแจ้งผล") || status.includes("Post-Counselling")) {
            let repRow = reportData.find(r => r[1] === caseId);
            operator = (repRow && repRow[4]) ? getFullNameByUsername(repRow[4]) : (completedBy ? getFullNameByUsername(completedBy) : "-");
          } else if (status.includes("Post-Counselling") || status.includes("กำลังแจ้งผล")) {
            operator = completedBy ? getFullNameByUsername(completedBy) : (assignedCounselor ? getFullNameByUsername(assignedCounselor) : "-");
          } else if (status.includes("COMPLETED") || status.includes("Completed") || status.includes("เสร็จสิ้น") || status.includes("REFERRED") || status.includes("ส่งต่อ")) {
            if (status.includes("REFERRED") || status.includes("ส่งต่อ")) {
              let refRow = refData.find(r => r[1] === caseId);
              operator = (refRow && refRow[4]) ? getFullNameByUsername(refRow[4]) : (completedBy ? getFullNameByUsername(completedBy) : "-");
            } else {
              operator = completedBy ? getFullNameByUsername(completedBy) : (assignedCounselor ? getFullNameByUsername(assignedCounselor) : "-");
            }
          } else {
            operator = completedBy ? getFullNameByUsername(completedBy) : (assignedCounselor ? getFullNameByUsername(assignedCounselor) : "-");
          }

          liveCases.push({
            caseId: caseData[i][0],
            regTime: formattedRegTime,
            uic: p[9],
            fullName: p[2] + p[3] + " " + p[4],
            status: status,
            operator: operator, 
            timeElapsed: timeElapsed,
            rawMinutes: diffMins,
            rawTimestamp: regTime.getTime()
          });
        }
      }
    }

    liveCases.sort((a, b) => b.rawTimestamp - a.rawTimestamp);

    return { success: true, data: { stats: stats, liveCases: liveCases } };
  } catch (e) {
    return { success: false, message: "Error: " + e.message };
  }
}

function getSystemSettingsData() {
  const userSheet = ensureSheetHeaders("Users", SHEET_HEADERS["Users"]);
  let users = [];
  if (userSheet.getLastRow() > 1) {
    let uData = userSheet.getDataRange().getValues();
    for (let i = 1; i < uData.length; i++) {
      users.push({
        userId: uData[i][0],
        username: uData[i][1],
        fullName: uData[i][3],
        role: uData[i][4],
        status: uData[i][7]
      });
    }
  }
  
  let kitSheet = ensureSheetHeaders("HIVTestKits", SHEET_HEADERS["HIVTestKits"]);
  let kits = [];
  let kData = kitSheet.getDataRange().getValues();
  for (let i = 1; i < kData.length; i++) {
    kits.push({
      code: kData[i][0],
      name: kData[i][1],
      lot: kData[i][2],
      exp: kData[i][3],
      qty: kData[i][4],
      unit: kData[i][5]
    });
  }
  
  return { success: true, data: { users: users, kits: kits } };
}

function updateStockQty(itemCode, newQty) {
  try {
    let kitSheet = ensureSheetHeaders("HIVTestKits", SHEET_HEADERS["HIVTestKits"]);
    let data = kitSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === itemCode) {
        kitSheet.getRange(i + 1, 5).setValue(newQty);
        break;
      }
    }
    return { success: true, message: "อัปเดตสต็อกสำเร็จ" };
  } catch(e) {
    return { success: false, message: e.message };
  }
}

function updatePassword(userId, newPassword) {
  try {
    const sheet = ensureSheetHeaders("Users", SHEET_HEADERS["Users"]);
    const data = sheet.getDataRange().getValues();
    for(let i = 1; i < data.length; i++) {
      if(data[i][0] === userId) {
        sheet.getRange(i + 1, 3).setValue(newPassword); 
        sheet.getRange(i + 1, 9).setValue("FALSE");
        return { success: true, message: "เปลี่ยนรหัสผ่านเรียบร้อยแล้ว" };
      }
    }
    return { success: false, message: "ไม่พบข้อมูลผู้ใช้งาน" };
  } catch (e) {
    return { success: false, message: "Error: " + e.message };
  }
}

function saveUserData(formData, actionUser) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    const sheet = ensureSheetHeaders("Users", SHEET_HEADERS["Users"]);
    const data = sheet.getDataRange().getValues();
    
    if (formData.userId) {
      for(let i = 1; i < data.length; i++) {
        if(data[i][0] === formData.userId) {
          sheet.getRange(i + 1, 2).setValue(formData.username);
          sheet.getRange(i + 1, 4).setValue(formData.fullName);
          sheet.getRange(i + 1, 5).setValue(formData.role);
          sheet.getRange(i + 1, 6).setValue(formData.email || "-");
          sheet.getRange(i + 1, 7).setValue(formData.phone || "-");
          writeAuditLog(actionUser.username, actionUser.role, "UPDATE", "Users", formData.userId, "Updated user details");
          break;
        }
      }
    } else {
      const newUserId = "USR" + new Date().getTime();
      const defaultPass = "123456"; 
      sheet.appendRow([
        newUserId, formData.username, defaultPass, formData.fullName, 
        formData.role, formData.email || "-", formData.phone || "-", 
        "Active", "TRUE", new Date(), ""
      ]);
      writeAuditLog(actionUser.username, actionUser.role, "CREATE", "Users", newUserId, "Created new user");
    }
    lock.releaseLock();
    return { success: true, message: "บันทึกข้อมูลผู้ใช้สำเร็จ" };
  } catch(e) {
    return { success: false, message: "Error: " + e.message };
  }
}

function toggleUserStatus(userId, currentStatus, actionUser) {
  try {
    const sheet = ensureSheetHeaders("Users", SHEET_HEADERS["Users"]);
    const data = sheet.getDataRange().getValues();
    const newStatus = currentStatus === "Active" ? "Inactive" : "Active";
    
    for(let i = 1; i < data.length; i++) {
      if(data[i][0] === userId) {
        sheet.getRange(i + 1, 8).setValue(newStatus);
        writeAuditLog(actionUser.username, actionUser.role, "STATUS_CHANGE", "Users", userId, `Changed status to ${newStatus}`);
        return { success: true, message: "ปรับสถานะสำเร็จ" };
      }
    }
  } catch(e) {
    return { success: false, message: "Error: " + e.message };
  }
}

function resetUserPassword(userId, actionUser) {
  try {
    const sheet = ensureSheetHeaders("Users", SHEET_HEADERS["Users"]);
    const data = sheet.getDataRange().getValues();
    const defaultPass = "123456"; 
    
    for(let i = 1; i < data.length; i++) {
      if(data[i][0] === userId) {
        sheet.getRange(i + 1, 3).setValue(defaultPass);
        sheet.getRange(i + 1, 9).setValue("TRUE"); 
        writeAuditLog(actionUser.username, actionUser.role, "RESET_PASS", "Users", userId, "Password reset by admin");
        return { success: true, message: "รีเซ็ตรหัสผ่านเป็น 123456 สำเร็จ" };
      }
    }
  } catch(e) {
    return { success: false, message: "Error: " + e.message };
  }
}

// LINE notify ถูกปิดไว้ในเวอร์ชัน Supabase (ไม่มี token ในโค้ด)
function sendLineNotify(messageText) { /* disabled */ }
function forceAuth() {}

function getAuditLogs() {
  try {
    const sheet = ensureSheetHeaders("AuditLogs", SHEET_HEADERS["AuditLogs"]);
    
    if (sheet.getLastRow() <= 1) {
      return { success: true, data: [] };
    }
    
    const data = sheet.getDataRange().getValues();
    let logs = [];
    
    for (let i = data.length - 1; i >= 1; i--) {
      if (logs.length >= 100) break; 
      
      let dateVal = data[i][0];
      let formattedDate = "";
      if (dateVal instanceof Date) {
        formattedDate = Utilities.formatDate(dateVal, "Asia/Bangkok", "dd/MM/yyyy HH:mm:ss");
      } else {
        formattedDate = String(dateVal);
      }
      
      logs.push({
        timestamp: formattedDate,
        username: data[i][1],
        role: data[i][2],
        action: data[i][3],
        module: data[i][4],
        recordId: data[i][5],
        description: data[i][6]
      });
    }
    
    return { success: true, data: logs };
  } catch (e) {
    return { success: false, message: "Error: " + e.message };
  }
}

function softDeleteCase(caseId, userInfo) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);

    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const deletedSheet = ensureSheetHeaders("Deleted", SHEET_HEADERS["Deleted"]); 
    const data = caseSheet.getDataRange().getValues();
    
    let found = false;
    let rowIndex = -1;
    let rowValues = [];

    for(let i = 1; i < data.length; i++) {
      if(data[i][0] === caseId) {
        rowIndex = i + 1;
        rowValues = [...data[i]];
        rowValues[4] = "DELETED"; 
        rowValues[8] = "TRUE";    
        rowValues[9] = userInfo.username;
        rowValues[10] = new Date();        
        rowValues[11] = "DELETED";         
        
        found = true;
        break;
      }
    }

    if (!found) {
      lock.releaseLock();
      return { success: false, message: "ไม่พบข้อมูลเคสนี้ในระบบ" };
    }

    deletedSheet.appendRow(rowValues);
    caseSheet.deleteRow(rowIndex);
    deleteRelatedCaseData(caseId);

    writeAuditLog(userInfo.username, userInfo.role, "DELETE", "MedicalRecord", caseId, "Deleted case, moved to Deleted sheet and removed from all rooms/system");
    
    lock.releaseLock();
    return { success: true, message: "ลบข้อมูล ย้ายไปชีต Deleted และล้างข้อมูลในห้องอื่นๆ สำเร็จ" };
  } catch(e) {
    return { success: false, message: e.message };
  }
}

function deleteRelatedCaseData(caseId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetsToCheck = [
    { name: "Counseling", caseColIndex: 1 },
    { name: "BloodCollection", caseColIndex: 1 },
    { name: "Specimens", caseColIndex: 1 },
    { name: "LabOrders", caseColIndex: 1 },
    { name: "LabResults", caseColIndex: 2 },
    { name: "Reports", caseColIndex: 1 },
    { name: "Referrals", caseColIndex: 1 },
    { name: "PrepPep", caseColIndex: 1 }
  ];

  sheetsToCheck.forEach(item => {
    let sheet = ss.getSheetByName(item.name);
    if (sheet && sheet.getLastRow() > 1) {
      let data = sheet.getDataRange().getValues();
      for (let i = data.length - 1; i >= 1; i--) {
        if (String(data[i][item.caseColIndex] || "").trim() === String(caseId).trim()) {
          sheet.deleteRow(i + 1);
        }
      }
    }
  });
}

function updateMyProfile(userId, profileData) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = ensureSheetHeaders("Users", SHEET_HEADERS["Users"]);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
       if (data[i][0] === userId) {
          sheet.getRange(i + 1, 4).setValue(profileData.fullName);
          sheet.getRange(i + 1, 6).setValue(profileData.email);
          sheet.getRange(i + 1, 7).setValue(profileData.phone);
          
          writeAuditLog(data[i][1], data[i][4], "UPDATE", "Profile", userId, "User updated their own profile");
          return { success: true, message: "อัปเดตโปรไฟล์สำเร็จ" };
       }
    }
    return { success: false, message: "ไม่พบผู้ใช้งานในระบบ" };
  } catch(e) {
    return { success: false, message: "Error: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

function getPatientForEdit(caseId) {
  try {
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
    const cases = caseSheet.getDataRange().getValues();
    const patients = patientSheet.getDataRange().getValues();

    let targetCase = cases.find(r => r[0] === caseId && String(r[8]) !== "TRUE");
    if (!targetCase) return { success: false, message: "ไม่พบข้อมูลเคสนี้ในระบบ" };

    let patientId = targetCase[1];
    let targetPatient = patients.find(r => r[0] === patientId);
    if (!targetPatient) return { success: false, message: "ไม่พบข้อมูลประวัติผู้รับบริการ" };

    let dob = targetPatient[6];
    let dobFormatted = "";
    if (dob) {
      let d = new Date(dob);
      let dd = String(d.getDate()).padStart(2, '0');
      let mm = String(d.getMonth() + 1).padStart(2, '0');
      let yyyy = d.getFullYear() + 543;
      dobFormatted = `${dd}/${mm}/${yyyy}`;
    }

    let regTime = targetCase[5];
    let regDateFormatted = "";
    if (regTime instanceof Date) {
      let rY = regTime.getFullYear();
      let rM = String(regTime.getMonth() + 1).padStart(2, '0');
      let rD = String(regTime.getDate()).padStart(2, '0');
      regDateFormatted = `${rY}-${rM}-${rD}`;
    }

    return {
      success: true,
      data: {
        caseId: targetCase[0],
        patientId: patientId,
        regDate: regDateFormatted,
        prefix: targetPatient[2] || "",
        firstName: targetPatient[3] || "",
        lastName: targetPatient[4] || "",
        citizenId: targetPatient[5] || "",
        birthDate: dobFormatted,
        age: targetPatient[7] || "",
        phone: targetPatient[8] || "",
        uic: targetPatient[9] || "",
        careRight: targetPatient[10] || "",
        targetGroup: targetPatient[11] || "",
        occupation: targetPatient[12] || "",
        hormone: targetPatient[13] || "",
        serviceType: targetCase[3] || targetPatient[14] || "",
        address: targetPatient[15] || "",
        notes: targetPatient[16] || ""
      }
    };
  } catch(e) {
    return { success: false, message: "Error: " + e.message };
  }
}

function updatePatientAndCase(formData, userInfo) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const pData = patientSheet.getDataRange().getValues();
    const cData = caseSheet.getDataRange().getValues();

    let pRowIndex = -1;
    for (let i = 1; i < pData.length; i++) {
      if (pData[i][0] === formData.patientId) {
        pRowIndex = i + 1;
        break;
      }
    }

    if (pRowIndex === -1) {
      return { success: false, message: "ไม่พบแถวข้อมูลผู้รับบริการที่ต้องการแก้ไข" };
    }

    let birthDateObj = "";
    if (formData.birthDate && formData.birthDate.includes('/')) {
      let parts = formData.birthDate.split('/');
      let yy = parseInt(parts[2], 10) - 543;
      birthDateObj = new Date(yy, parseInt(parts[1], 10) - 1, parseInt(parts[0], 10));
    }

    const uic = generateUIC(formData.firstName, formData.lastName, birthDateObj);

    patientSheet.getRange(pRowIndex, 3).setValue(formData.prefix);
    patientSheet.getRange(pRowIndex, 4).setValue(formData.firstName);
    patientSheet.getRange(pRowIndex, 5).setValue(formData.lastName);
    patientSheet.getRange(pRowIndex, 6).setValue("'" + formData.citizenId); 
    patientSheet.getRange(pRowIndex, 7).setValue(birthDateObj);
    patientSheet.getRange(pRowIndex, 8).setValue(formData.age);
    patientSheet.getRange(pRowIndex, 9).setValue("'" + formData.phone); 
    patientSheet.getRange(pRowIndex, 10).setValue(uic);
    patientSheet.getRange(pRowIndex, 11).setValue(formData.careRight);
    patientSheet.getRange(pRowIndex, 12).setValue(formData.targetGroup);
    patientSheet.getRange(pRowIndex, 13).setValue(formData.occupation);
    patientSheet.getRange(pRowIndex, 14).setValue(formData.hormone);
    patientSheet.getRange(pRowIndex, 15).setValue(formData.serviceType); 
    patientSheet.getRange(pRowIndex, 16).setValue(formData.address);
    patientSheet.getRange(pRowIndex, 17).setValue(formData.notes);

    for (let j = 1; j < cData.length; j++) {
      if (cData[j][0] === formData.caseId && String(cData[j][8]) !== "TRUE") {
        let origRegTime = cData[j][5];
        let newRegDate = new Date(formData.regDate);
        
        if (origRegTime instanceof Date) {
          newRegDate.setHours(origRegTime.getHours(), origRegTime.getMinutes(), origRegTime.getSeconds());
        }

        caseSheet.getRange(j + 1, 4).setValue(formData.serviceType); 
        caseSheet.getRange(j + 1, 6).setValue(newRegDate);           
        caseSheet.getRange(j + 1, 10).setValue(userInfo.username); 
        caseSheet.getRange(j + 1, 11).setValue(new Date());        
        caseSheet.getRange(j + 1, 12).setValue("EDITED");          
        break;
      }
    }

    writeAuditLog(userInfo.username, userInfo.role, "UPDATE", "MedicalRecord", formData.caseId, `Updated patient record: ${formData.firstName} ${formData.lastName}`);

    return { success: true, message: "บันทึกการแก้ไขเรียบร้อยแล้ว", data: { uic: uic } };
  } catch(e) {
    return { success: false, message: "Error: " + e.message };
  } finally {
    lock.releaseLock();
  }
}

function getPatientListPaginated(page, limit, mode, startDateStr, endDateStr) {
  try {
    const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const patientData = patientSheet.getDataRange().getValues();
    const caseData = caseSheet.getDataRange().getValues();
    const visitCounts = getVisitCountsMap(caseData);
    
    let labOrders = [];
    const labOrderSheet = ensureSheetHeaders("LabOrders", SHEET_HEADERS["LabOrders"]);
    if (labOrderSheet.getLastRow() > 0) {
      labOrders = labOrderSheet.getDataRange().getValues();
    }
    
    let list = [];
    let now = new Date();
    
    for (let i = caseData.length - 1; i >= 1; i--) {
      let c = caseData[i];
      if (c[8] === true || c[8] === "TRUE") continue; 
      
      let regTime = new Date(c[5]);
      
      if (mode === 'today') {
        if (regTime.toDateString() !== now.toDateString()) continue;
      } else if (mode === 'custom' && startDateStr && endDateStr) {
        let start = new Date(startDateStr);
        start.setHours(0, 0, 0, 0);
        let end = new Date(endDateStr);
        end.setHours(23, 59, 59, 999);
        if (regTime < start || regTime > end) continue;
      }
      
      let p = patientData.find(row => row[0] === c[1]);
      if (p) {
        let endTime = now;
        let status = String(c[4] || "");
        
        if ((status.includes("COMPLETED") || status.includes("เสร็จสิ้น")) && c[10]) { 
          let updateTime = new Date(c[10]);
          if (!isNaN(updateTime.getTime())) endTime = updateTime;
        }
        
        let diffMs = Math.max(0, endTime - regTime);
        let diffMins = Math.floor(diffMs / 60000);
        let hours = Math.floor(diffMins / 60);
        let mins = diffMins % 60;
        let timeStr = hours > 0 ? `${hours} ชม. ${mins} นาที` : `${mins} นาที`;
        
        let elapsedTime = (status.includes("COMPLETED") || status.includes("เสร็จสิ้น")) ? `✅ ${timeStr}` : `⏳ ${timeStr}`;

        let order = labOrders.find(row => row[1] === c[0]);
        let labNo = order ? order[2] : "-";

        list.push({
          caseId: c[0], patientId: p[0], citizenId: p[5], uic: p[9],
          fullName: String(p[2] || "") + String(p[3] || "") + " " + String(p[4] || ""),
          serviceType: c[3], status: status,
          visitPurpose: getCasePurpose(c),
          labNo: labNo,
          regTime: Utilities.formatDate(regTime, "Asia/Bangkok", "dd/MM/yyyy HH:mm"),
          patientType: getPatientTypeHtml(visitCounts[p[0]] || 1),
          rawTimestamp: regTime.getTime(),
          elapsedTime: elapsedTime 
        });
      }
    }
    
    list.sort((a, b) => b.rawTimestamp - a.rawTimestamp);
    
    let totalItems = list.length;
    let totalPages = Math.ceil(totalItems / limit) || 1;
    if (page > totalPages) page = totalPages;
    if (page < 1) page = 1;
    
    let startIndex = (page - 1) * limit;
    let endIndex = startIndex + limit;
    let paginatedData = list.slice(startIndex, endIndex);
    
    return {
      success: true,
      data: paginatedData,
      page: page,
      limit: limit,
      totalItems: totalItems,
      totalPages: totalPages
    };
  } catch (e) {
    return { success: false, message: "Error: " + e.message };
  }
}

function getPatientDetailsByPatientId(patientId) {
  try {
    const pSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
    const pData = pSheet.getDataRange().getValues();
    
    for (let i = 1; i < pData.length; i++) {
      if (pData[i][0] === patientId) {
        let d = pData[i];
        let dob = d[6];
        let dobFormatted = "";
        if (dob instanceof Date) {
          let dd = String(dob.getDate()).padStart(2, '0');
          let mm = String(dob.getMonth() + 1).padStart(2, '0');
          let yyyy = dob.getFullYear() + 543;
          dobFormatted = `${dd}/${mm}/${yyyy}`;
        }
        
        return {
          success: true,
          data: {
            patientId: d[0],
            prefix: d[2] || "",         
            firstName: d[3] || "",      
            lastName: d[4] || "",       
            citizenId: d[5] || "",      
            birthDate: dobFormatted,    
            age: d[7] || "",            
            phone: d[8] || "",          
            uic: d[9] || "",            
            careRight: d[10] || "",     
            targetGroup: d[11] || "",   
            occupation: d[12] || "",    
            hormone: d[13] || "",       
            serviceType: d[14] || "",   
            address: d[15] || "",       
            notes: d[16] || "-"         
          }
        };
      }
    }
    return { success: false, message: "ไม่พบข้อมูลผู้ป่วยในชีต Patients" };
  } catch (e) {
    return { success: false, message: "Error: " + e.message };
  }
}

function getTestMasterData() {
  try {
    let sheet = ensureSheetHeaders("TestMaster", SHEET_HEADERS["TestMaster"]);
    let interpSheet = ensureSheetHeaders("InterpMaster", SHEET_HEADERS["InterpMaster"]);
    
    if (interpSheet.getLastColumn() === 6 && interpSheet.getRange(1, 3).getValue() !== "TargetKit") {
       interpSheet.insertColumnAfter(2);
       interpSheet.getRange(1, 3).setValue("TargetKit");
       let lr = interpSheet.getLastRow();
       if(lr > 1) interpSheet.getRange(2, 3, lr - 1, 1).setValue("ทั้งหมด");
    }
    
    const data = sheet.getDataRange().getValues();
    let tests = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][6] !== "Inactive") {
        tests.push({
          testId: data[i][0], testName: data[i][1], testKit: data[i][2] || "-", 
          testType: data[i][3], options: JSON.parse(data[i][4] || "[]"),
          conditions: JSON.parse(data[i][5] || "{}"), inputType: data[i][7] || "Select", 
          unit: data[i][8] || "", reference: data[i][9] || ""        
        });
      }
    }
    
    const interpData = interpSheet.getDataRange().getValues();
    let interps = [];
    for (let i = 1; i < interpData.length; i++) {
      if (interpData[i][6] !== "Inactive") {
        interps.push({
          interpId: interpData[i][0], 
          targetTest: interpData[i][1],
          targetKit: interpData[i][2], 
          conditions: JSON.parse(interpData[i][3] || "[]"),
          finalResult: interpData[i][4], 
          resultColor: interpData[i][5]
        });
      }
    }

    return { success: true, data: tests, interps: interps };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function saveInterpMaster(formData, userInfo) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    let sheet = ensureSheetHeaders("InterpMaster", SHEET_HEADERS["InterpMaster"]);
    
    const interpId = formData.interpId || ("INT-" + new Date().getTime());
    const conditionsJson = JSON.stringify(formData.conditions);
    
    if (formData.interpId) {
      const data = sheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        if (data[i][0] === formData.interpId) {
          sheet.getRange(i + 1, 2).setValue(formData.targetTest);
          sheet.getRange(i + 1, 3).setValue(formData.targetKit || "ทั้งหมด"); 
          sheet.getRange(i + 1, 4).setValue(conditionsJson);
          sheet.getRange(i + 1, 5).setValue(formData.finalResult);
          sheet.getRange(i + 1, 6).setValue(formData.resultColor);
          break;
        }
      }
    } else {
      sheet.appendRow([interpId, formData.targetTest, formData.targetKit || "ทั้งหมด", conditionsJson, formData.finalResult, formData.resultColor, "Active"]);
    }
    
    lock.releaseLock();
    return { success: true, message: "บันทึกกฎการแปลผลสำเร็จ" };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function getLabResultForm(caseId) {
  try {
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
    const cnsSheet = ensureSheetHeaders("Counseling", SHEET_HEADERS["Counseling"]);
    const orderSheet = ensureSheetHeaders("LabOrders", SHEET_HEADERS["LabOrders"]);
    const testMasterSheet = ensureSheetHeaders("TestMaster", SHEET_HEADERS["TestMaster"]);
    const interpSheet = ensureSheetHeaders("InterpMaster", SHEET_HEADERS["InterpMaster"]);
    const resultSheet = ensureSheetHeaders("LabResults", SHEET_HEADERS["LabResults"]);
    
    const caseData = caseSheet.getDataRange().getValues();
    let targetCase = caseData.find(r => r[0] === caseId && String(r[8]) !== "TRUE");
    if (!targetCase) return { success: false, message: "ไม่พบข้อมูล Case ในระบบ" };
    let targetStatus = String(targetCase[4] || "");
    if (targetStatus.includes("COMPLETED") || targetStatus.includes("เสร็จสิ้น")) {
      return { success: false, message: "Case นี้ส่งมอบผลและเสร็จสิ้นกระบวนการไปแล้ว ไม่สามารถแก้ไขได้" };
    }

    const pData = patientSheet.getDataRange().getValues();
    let pRow = pData.find(r => r[0] === targetCase[1]);

    const cnsData = cnsSheet.getDataRange().getValues();
    let requestedTests = "-";
    for (let j = cnsData.length - 1; j >= 1; j--) {
       if (cnsData[j][1] === caseId) { requestedTests = cnsData[j][8] || "-"; break; }
    }
    let requiredTestNames = String(requestedTests).split(',').map(s => s.trim()).filter(s => s && s !== "-");

    const orderData = orderSheet.getDataRange().getValues();
    let orderRow = orderData.find(r => r[1] === caseId);
    let labNo = orderRow ? orderRow[2] : "-";
    let receiveTime = orderRow && orderRow[4] ? new Date(orderRow[4]) : new Date();
    
    let now = new Date();
    let diffMs = Math.max(0, now - receiveTime);
    let diffMins = Math.floor(diffMs / 60000);
    let hours = Math.floor(diffMins / 60);
    let mins = diffMins % 60;
    let waitingTime = hours > 0 ? `${hours} ชม. ${mins} นาที` : `${mins} นาที`;

    const tmData = testMasterSheet.getDataRange().getValues();
    let testConfigs = [];
    for(let i=1; i<tmData.length; i++) {
       if(tmData[i][6] !== "Inactive") {
          testConfigs.push({
            testId: tmData[i][0], testName: tmData[i][1], testKit: tmData[i][2] || "-",
            testType: tmData[i][3], options: JSON.parse(tmData[i][4] || "[]"), conditions: JSON.parse(tmData[i][5] || "{}"),
            inputType: tmData[i][7] || "Select", unit: tmData[i][8] || "", reference: tmData[i][9] || ""
          });
       }
    }

    let interpConfigs = [];
    if (interpSheet.getLastRow() > 0) {
      let intData = interpSheet.getDataRange().getValues();
      for(let i=1; i<intData.length; i++) {
         if (intData[i][6] !== "Inactive") { 
            interpConfigs.push({
              interpId: intData[i][0], 
              targetTest: intData[i][1],
              targetKit: intData[i][2], 
              conditions: JSON.parse(intData[i][3] || "[]"),
              finalResult: intData[i][4], 
              resultColor: intData[i][5]
            });
         }
      }
    }

    let existingResults = [];
    let savedRemarks = "";
    
    if (resultSheet.getLastRow() > 0) {
       let rData = resultSheet.getDataRange().getValues();
       let caseRows = rData.filter(r => r[2] === caseId);
       if (caseRows.length > 0) {
          savedRemarks = caseRows[0][15] || "";
          caseRows.forEach(d => {
             if (d[11]) {
                existingResults.push({
                   testId: d[10], testName: d[11], testKit: d[12],
                   result: d[13], interp: d[14], remarks: d[15]
                });
             }
          });
       }
    }

    return {
      success: true,
      data: {
        caseId: caseId, labNo: labNo, uic: pRow ? pRow[9] : "-", fullName: pRow ? (pRow[2] || "") + (pRow[3] || "") + " " + (pRow[4] || "") : "-",
        citizenId: pRow ? String(pRow[5] || "").replace(/'/g, "") : "-",
        serviceType: targetCase[3], requestedTests: requestedTests, requiredTestNames: requiredTestNames, 
        receiveTime: Utilities.formatDate(receiveTime, "Asia/Bangkok", "dd/MM/yyyy HH:mm"),
        waitingTime: waitingTime, testConfigs: testConfigs, interpConfigs: interpConfigs, 
        existingResults: existingResults, savedRemarks: savedRemarks
      }
    };
  } catch(e) {
    return { success: false, message: "Error: " + e.message };
  }
}

function saveTestMaster(formData, userInfo) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    let sheet = ensureSheetHeaders("TestMaster", SHEET_HEADERS["TestMaster"]);
    
    const testId = formData.testId || ("TST-" + new Date().getTime());
    if (formData.testId) {
      const data = sheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        if (data[i][0] === formData.testId) {
          sheet.getRange(i + 1, 2).setValue(formData.testName);
          sheet.getRange(i + 1, 3).setValue(formData.testKit); 
          sheet.getRange(i + 1, 4).setValue(formData.testType);
          sheet.getRange(i + 1, 5).setValue(JSON.stringify(formData.options));
          sheet.getRange(i + 1, 6).setValue(JSON.stringify(formData.conditions));
          sheet.getRange(i + 1, 8).setValue(formData.inputType || "Select");
          sheet.getRange(i + 1, 9).setValue(formData.unit || "");
          sheet.getRange(i + 1, 10).setValue(formData.reference || "");
          break;
        }
      }
    } else {
      sheet.appendRow([testId, formData.testName, formData.testKit, formData.testType, JSON.stringify(formData.options), JSON.stringify(formData.conditions), "Active", formData.inputType || "Select", formData.unit || "", formData.reference || ""]);
    }
    
    lock.releaseLock();
    return { success: true, message: "บันทึกรายการตรวจสำเร็จ" };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function deleteInterpRule(interpId, userInfo) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    let sheet = ensureSheetHeaders("InterpMaster", SHEET_HEADERS["InterpMaster"]);
    
    const data = sheet.getDataRange().getValues();
    let deleted = false;
    
    for (let i = data.length - 1; i >= 1; i--) {
      if (data[i][0] === interpId) {
        sheet.deleteRow(i + 1);
        deleted = true;
        break;
      }
    }
    
    if (deleted && userInfo) {
      writeAuditLog(userInfo.username, userInfo.role, "DELETE", "InterpMaster", interpId, "Deleted interpretation rule");
    }
    
    lock.releaseLock();
    
    if (deleted) {
      return { success: true, message: "ลบกฎการแปลผลสำเร็จ" };
    } else {
      return { success: false, message: "ไม่พบข้อมูลที่ต้องการลบในระบบ" };
    }
  } catch (e) {
    return { success: false, message: "Error: " + e.message };
  }
}

function getSidebarBadgeCounts() {
  try {
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const caseData = caseSheet.getDataRange().getValues();

    let counts = {
      counseling: 0,
      blood: 0,
      lab: 0
    };

    for (let i = 1; i < caseData.length; i++) {
      if (String(caseData[i][8]) === "TRUE") continue; 

      let status = String(caseData[i][4] || "");

      if (status.includes("REGISTERED") || status.includes("ลงทะเบียน") || status.includes("Pre-Counselling") || status.includes("กำลังให้คำปรึกษา")) {
        counts.counseling++; 
      } else if (status.includes("WAITING_BLOOD") || status.includes("Waiting-Blood Draw") || status.includes("รอเจาะเลือด")) {
        counts.blood++; 
      } else if (status.includes("WAITING_LAB") || status.includes("RECEIVED_BY_LAB") || status.includes("Sample Pending") || status.includes("รอรับสิ่งส่งตรวจ") || status.includes("Lab Testing") || status.includes("กำลังตรวจวิเคราะห์") || status.includes("REPORTED") || status.includes("Reported") || status.includes("รายงานผลแล้ว") || status.includes("APPROVED") || status.includes("Approved") || status.includes("อนุมัติผลแล้ว")) {
        counts.lab++; 
      }
    }

    return { success: true, data: counts };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function startPostCounseling(caseId, userInfo) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const cData = caseSheet.getDataRange().getValues();
    for (let i = 1; i < cData.length; i++) {
      if (cData[i][0] === caseId && String(cData[i][8]) !== "TRUE") {
        caseSheet.getRange(i + 1, 5).setValue("กำลังแจ้งผล (Post-Counselling)");
        caseSheet.getRange(i + 1, 10).setValue(userInfo ? userInfo.username : "Unknown");
        break;
      }
    }
    lock.releaseLock();
    return { success: true };
  } catch(e) {
    return { success: false, message: e.message };
  }
}

function completeCounselingCase(payload, userInfo) {
  try {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const cData = caseSheet.getDataRange().getValues();
    
    let statusToSet = "เสร็จสิ้น (Completed)";

    if (payload.isReferral) {
      let refSheet = ensureSheetHeaders("Referrals", SHEET_HEADERS["Referrals"]);
      let refData = refSheet.getDataRange().getValues();
      let existingRef = -1;
      for (let r = 1; r < refData.length; r++) {
        if (refData[r][1] === payload.caseId) { existingRef = r + 1; break; }
      }
      if (existingRef === -1) {
        const summary = getCaseResultSummaryById(payload.caseId);
        refSheet.appendRow(buildReferralRow(payload.caseId, payload, userInfo, summary));
        sendLineNotify(`\n🏥 ส่งต่อเคสผลบวก\nCase ID: ${payload.caseId}\nส่งต่อเรื่อง: ${payload.referralFor || getReferralForText(summary) || "-"}\nปลายทาง: ${payload.destination}`);
      } else {
        // มีข้อมูลส่งต่ออยู่แล้ว (ส่งต่อจากแท็บงานส่งต่อก่อนแจ้งผล) -> อัปเดตปลายทาง/นัดหมาย
        if (payload.destination) refSheet.getRange(existingRef, 3).setValue(payload.destination);
        if (payload.appointmentDate) refSheet.getRange(existingRef, 10).setValue(payload.appointmentDate);
        if (payload.contact) refSheet.getRange(existingRef, 11).setValue(payload.contact);
        refSheet.getRange(existingRef, 15).setValue(userInfo.username);
        refSheet.getRange(existingRef, 16).setValue(new Date());
      }
      writeAuditLog(userInfo.username, userInfo.role, "CREATE", "Referral", payload.caseId, "Referred patient to " + payload.destination);
    }

    for (let i = 1; i < cData.length; i++) {
      if (cData[i][0] === payload.caseId && String(cData[i][8]) !== "TRUE") {
        caseSheet.getRange(i + 1, 5).setValue(statusToSet);
        caseSheet.getRange(i + 1, 10).setValue(userInfo.username); 
        caseSheet.getRange(i + 1, 11).setValue(new Date());        
        if (payload.finalNotes) caseSheet.getRange(i + 1, 13).setValue(payload.finalNotes);
        break;
      }
    }

    if (payload.finalNotes) writeAuditLog(userInfo.username, userInfo.role, "UPDATE", "PostCounseling", payload.caseId, "Final Notes: " + payload.finalNotes);
    lock.releaseLock();
    return { success: true, message: payload.isReferral ? "บันทึกงานส่งต่อและปิดเคสสำเร็จ" : "แจ้งผลและปิดเคสเสร็จสิ้น" };
  } catch(e) { return { success: false, message: "Error: " + e.message }; }
}

function getCompletedLabCases() {
  const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
  const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
  const reportSheet = ensureSheetHeaders("Reports", SHEET_HEADERS["Reports"]);
  const caseData = caseSheet.getDataRange().getValues();
  const patientData = patientSheet.getDataRange().getValues();
  const reportData = reportSheet.getLastRow() > 0 ? reportSheet.getDataRange().getValues() : [];
  
  let labOrders = [];
  const orderSheet = ensureSheetHeaders("LabOrders", SHEET_HEADERS["LabOrders"]);
  if (orderSheet.getLastRow() > 0) labOrders = orderSheet.getDataRange().getValues();

  let queue = [];
  let count = 0;
  for (let i = caseData.length - 1; i >= 1; i--) {
    let status = String(caseData[i][4] || "");
    if ((status.includes("COMPLETED") || status.includes("Completed") || status.includes("เสร็จสิ้น") || status.includes("REFERRED") || status.includes("ส่งต่อ")) && String(caseData[i][8]) !== "TRUE") {
      let caseId = caseData[i][0];
      let p = patientData.find(row => row[0] === caseData[i][1]);
      let r = reportData.find(row => row[1] === caseId);
      
      let order = labOrders.find(row => row[1] === caseId);
      let labNo = order ? order[2] : "-";
      
      if (p && labNo !== "-") {
        queue.push({
          caseId: caseId,
          labNo: labNo, 
          uic: p[9],
          citizenId: String(p[5] || "").replace(/'/g, ""),
          fullName: p[2] + p[3] + " " + p[4],
          regTime: Utilities.formatDate(new Date(caseData[i][5]), "Asia/Bangkok", "dd/MM/yyyy HH:mm"),
          status: status,
          pdfUrl: r ? r[6] : ""
        });
        count++;
        if(count >= 200) break; 
      }
    }
  }
  return { success: true, data: queue };
}

function getOtherCounselingQueue() {
  const cnsSheet = ensureSheetHeaders("Counseling", SHEET_HEADERS["Counseling"]);
  const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
  const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);

  if (cnsSheet.getLastRow() === 0) return { success: true, data: [] };

  const cnsData = cnsSheet.getDataRange().getValues();
  const caseData = caseSheet.getDataRange().getValues();
  const patientData = patientSheet.getDataRange().getValues();

  let queue = [];
  for (let i = cnsData.length - 1; i >= 1; i--) {
    if (String(cnsData[i][12]).toUpperCase() === "TRUE") {
      let caseId = cnsData[i][1];
      let caseRow = caseData.find(row => row[0] === caseId && String(row[8]) !== "TRUE"); 
      
      if (caseRow) {
        let p = patientData.find(row => row[0] === caseRow[1]);
        if (p) {
          queue.push({
            caseId: caseId,
            uic: p[9],
            fullName: (p[2] || "") + (p[3] || "") + " " + (p[4] || ""),
            prepPepNotes: cnsData[i][13] || "-", 
            otherNotes: cnsData[i][14] || "-",   
            counselor: cnsData[i][9], 
            timestamp: Utilities.formatDate(new Date(cnsData[i][10]), "Asia/Bangkok", "dd/MM/yyyy HH:mm")
          });
        }
      }
    }
  }
  return { success: true, data: queue };
}

function getCounselingReportData() {
  try {
    const caseSheet = ensureSheetHeaders("Cases", SHEET_HEADERS["Cases"]);
    const patientSheet = ensureSheetHeaders("Patients", SHEET_HEADERS["Patients"]);
    const caseData = caseSheet.getDataRange().getValues();
    const patientData = patientSheet.getDataRange().getValues();
    
    let cnsData = [];
    const cnsSheet = ensureSheetHeaders("Counseling", SHEET_HEADERS["Counseling"]);
    if (cnsSheet.getLastRow() > 0) cnsData = cnsSheet.getDataRange().getValues();
    
    let refData = [];
    const refSheet = ensureSheetHeaders("Referrals", SHEET_HEADERS["Referrals"]);
    if (refSheet.getLastRow() > 0) refData = refSheet.getDataRange().getValues();

    let report = [];
    
    for (let i = caseData.length - 1; i >= 1; i--) {
      if (String(caseData[i][8]) === "TRUE") continue; 
      
      let caseId = caseData[i][0];
      let status = caseData[i][4];
      let regDate = Utilities.formatDate(new Date(caseData[i][5]), "Asia/Bangkok", "dd/MM/yyyy HH:mm");
      
      let p = patientData.find(row => row[0] === caseData[i][1]) || [];
      let cns = cnsData.find(row => row[1] === caseId) || [];
      let ref = refData.find(row => row[1] === caseId) || [];
      
      let postNotes = caseData[i][12] || "-";

      let dobFormatted = "-";
      if (p[6]) {
        let d = new Date(p[6]);
        if (!isNaN(d.getTime())) {
          dobFormatted = `${String(d.getDate()).padStart(2, '0')}/${String(d.getMonth() + 1).padStart(2, '0')}/${d.getFullYear() + 543}`;
        } else {
          dobFormatted = p[6];
        }
      }
      
      let citizenId = p[5] ? String(p[5]).replace(/'/g, "") : "-";
      let phone = p[8] ? String(p[8]).replace(/'/g, "") : "-";
      let age = p[7] || "-";
      let sex = p[11] || "-";

      let history = cns[2] ? `${cns[2]} ${cns[3] ? '('+cns[3]+')' : ''}` : "-";
      let risk = cns[4] ? `${cns[4]} ${cns[5] ? '('+cns[5]+' '+cns[6]+')' : ''}` : "-";
      let consent = cns[7] || "-";
      let testItems = cns[8] || "-";
      let preNotes = cns[15] || "-";
      let counselor = cns[9] || "-";
      
      let prepNotes = cns[13] || "";
      let otherNotes = cns[14] || "";
      let otherCnsText = "-";
      if (String(cns[12]).toUpperCase() === "TRUE") {
         let texts = [];
         if(prepNotes) texts.push("PrEP/PEP: " + prepNotes);
         if(otherNotes) texts.push("อื่นๆ: " + otherNotes);
         otherCnsText = texts.join(" | ") || "ให้คำปรึกษาอื่นๆ";
      }
      
      let referralText = ref.length > 0 ? `${ref[6] ? '[' + ref[6] + '] ' : ''}${ref[2]} (หมายเหตุ: ${ref[3] || '-'}) - สถานะ: ${ref[11] || REFERRAL_STATUS_DEFAULT}` : "-";
      
      report.push({
        regDate: regDate,
        caseId: caseId,
        uic: p[9] || "-",
        fullName: (p[2] || "") + (p[3] || "") + " " + (p[4] || ""),
        visitPurpose: getCasePurpose(caseData[i]),
        birthDate: dobFormatted,
        sex: sex,
        age: age,
        citizenId: citizenId,
        phone: phone,
        status: status,
        history: history,
        risk: risk,
        consent: consent,
        testItems: testItems,
        preNotes: preNotes,
        otherCnsTest: otherCnsText,
        referralText: referralText,
        postNotes: postNotes,
        counselor: counselor
      });
    }
    return { success: true, data: report };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

return { SHEET_HEADERS: SHEET_HEADERS, functions: {
  ensureSheetHeaders: ensureSheetHeaders,
  isPrepPurpose: isPrepPurpose,
  getCasePurpose: getCasePurpose,
  formatElapsed: formatElapsed,
  formatThaiDob: formatThaiDob,
  classifyResultText: classifyResultText,
  detectTestCategory: detectTestCategory,
  summarizeCaseResults: summarizeCaseResults,
  getReferralForText: getReferralForText,
  getFullNameByUsername: getFullNameByUsername,
  setupSystem: setupSystem,
  writeAuditLog: writeAuditLog,
  hashPassword: hashPassword,
  loginUser: loginUser,
  generateUIC: generateUIC,
  registerPatientAndCase: registerPatientAndCase,
  getVisitCountsMap: getVisitCountsMap,
  getPatientTypeHtml: getPatientTypeHtml,
  getPatientList: getPatientList,
  getCounselingQueue: getCounselingQueue,
  getPrepPepQueue: getPrepPepQueue,
  savePrepPepCounseling: savePrepPepCounseling,
  changeCasePurpose: changeCasePurpose,
  assignCounselor: assignCounselor,
  saveCounselingData: saveCounselingData,
  getPostCounselingQueue: getPostCounselingQueue,
  getCounselorList: getCounselorList,
  transferCaseCounselor: transferCaseCounselor,
  buildReferralRow: buildReferralRow,
  getCaseResultSummaryById: getCaseResultSummaryById,
  saveReferralCase: saveReferralCase,
  updateReferralFollowUp: updateReferralFollowUp,
  fmtDateCell: fmtDateCell,
  getReferralQueue: getReferralQueue,
  getOrCreateLabNo: getOrCreateLabNo,
  getBloodQueue: getBloodQueue,
  startBloodDraw: startBloodDraw,
  saveBloodDraw: saveBloodDraw,
  getLabTasks: getLabTasks,
  getPatientByCitizenId: getPatientByCitizenId,
  getPatientHistory: getPatientHistory,
  receiveSpecimen: receiveSpecimen,
  saveLabResult: saveLabResult,
  submitLabResults: submitLabResults,
  getApproveQueue: getApproveQueue,
  submitApproveResult: submitApproveResult,
  getCaseDetailForApprove: getCaseDetailForApprove,
  getApprovedForPDF: getApprovedForPDF,
  generatePDFReport: generatePDFReport,
  authorizeDrive: authorizeDrive,
  getDashboardData: getDashboardData,
  getSystemSettingsData: getSystemSettingsData,
  updateStockQty: updateStockQty,
  updatePassword: updatePassword,
  saveUserData: saveUserData,
  toggleUserStatus: toggleUserStatus,
  resetUserPassword: resetUserPassword,
  sendLineNotify: sendLineNotify,
  forceAuth: forceAuth,
  getAuditLogs: getAuditLogs,
  softDeleteCase: softDeleteCase,
  deleteRelatedCaseData: deleteRelatedCaseData,
  updateMyProfile: updateMyProfile,
  getPatientForEdit: getPatientForEdit,
  updatePatientAndCase: updatePatientAndCase,
  getPatientListPaginated: getPatientListPaginated,
  getPatientDetailsByPatientId: getPatientDetailsByPatientId,
  getTestMasterData: getTestMasterData,
  saveInterpMaster: saveInterpMaster,
  getLabResultForm: getLabResultForm,
  saveTestMaster: saveTestMaster,
  deleteInterpRule: deleteInterpRule,
  getSidebarBadgeCounts: getSidebarBadgeCounts,
  startPostCounseling: startPostCounseling,
  completeCounselingCase: completeCounselingCase,
  getCompletedLabCases: getCompletedLabCases,
  getOtherCounselingQueue: getOtherCounselingQueue,
  getCounselingReportData: getCounselingReportData
} };
};
