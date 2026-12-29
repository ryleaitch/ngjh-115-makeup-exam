/**
 * 南崗國中 考科補考系統 - Google Apps Script 後端 (Code.gs)
 * 版本：v2.0
 * 更新重點：
 * 1. 學生端：班級座號 + 姓名 + 個人驗證碼（核對補考名單與補考領域）
 * 2. 後台端：管理員白名單 + 密碼驗證（預設密碼由 ScriptProperties 設定，首次進入強制更改）
 * 3. 教師端：校內帳號自動驗證或「教師 Email + 教師上傳通行碼」驗證
 * 4. 併發寫入鎖 (LockService)、交卷後端重驗時間與防重複交卷、批次重算效能優化
 */

// ==================== 系統核心設定 ====================
// ⚠️ 公開版本：敏感設定（試算表 ID、雲端資料夾 ID、管理員白名單、預設密碼）
//    改由 Google Apps Script「專案設定 → 指令碼屬性 (Script Properties)」讀取，
//    部署前請參閱 README.md 設定對應屬性，避免機敏資訊外流。
const CONFIG = {
  // 備用管理員白名單（建議改設於指令碼屬性 NGJH_ADMIN_WHITELIST，以逗號分隔）
  ADMIN_WHITELIST: [
    'admin@ngjh.ntct.edu.tw'
  ],
  // 允許的校內網域（亦可透過指令碼屬性 NGJH_ALLOWED_DOMAIN 覆蓋）
  ALLOWED_DOMAIN: '@ngjh.ntct.edu.tw',
  // 備用預設密碼（實際請設於指令碼屬性 NGJH_DEFAULT_ADMIN_PASSWORD，首次登入強制更改）
  DEFAULT_ADMIN_PASSWORD: '000000',
  // 備用預設教師上傳通行碼（實際請設於指令碼屬性 NGJH_TEACHER_PASSCODE 或於後臺修改）
  DEFAULT_TEACHER_PASSCODE: 'CHANGE_ME',
  // Session 有效秒數（2 小時）
  SESSION_TTL_SEC: 7200,
  // 試算表工作表名稱
  SHEETS: {
    EXAMS: '試卷與解答',
    SCHEDULE: '早修排程',
    ROSTER: '補考名單',
    RECORDS: '作答與成績'
  },
  // 各工作表預設標題列
  SHEET_HEADERS: {
    '試卷與解答': [
      '試卷ID', '學期', '年級', '領域', '科目', 'PDF檔案ID', 'PDF預覽網址',
      '總題數', '答案陣列(JSON)', '配分陣列(JSON)', '上傳者Email', '更新時間',
      '題型模式', '非選配分上限'
    ],
    '早修排程': [
      '排程ID', '學期', '年級', '領域', '開始時間', '結束時間', '強制狀態'
    ],
    '補考名單': [
      '班級座號', '姓名', '年級', '需補考領域(逗號分隔)', '個人驗證碼'
    ],
    '作答與成績': [
      '紀錄ID', '班級座號', '姓名', '年級', '領域', '學期',
      '作答明細(JSON)', '單科分數(JSON)', '領域總分', '是否及格', '繳交時間', '備註'
    ]
  },
  // 領域與子科目對應設定
  DOMAINS: {
    '語文': ['國文', '英語', '本土語'],
    '數學': ['數學'],
    '自然': {
      '7': ['生物'],
      '8': ['理化'],
      '9': ['理化', '地科']
    },
    '社會': ['歷史', '地理', '公民']
  },
  // 備用 ID（建議設於指令碼屬性 NGJH_DRIVE_FOLDER_ID 與 NGJH_SPREADSHEET_ID）
  DRIVE_FOLDER_ID: 'YOUR_DRIVE_FOLDER_ID_HERE',
  SPREADSHEET_ID: 'YOUR_SPREADSHEET_ID_HERE'
};

const PROP_KEYS = {
  ADMIN_PWD_HASH: 'NGJH_ADMIN_PWD_HASH',
  ADMIN_PWD_SALT: 'NGJH_ADMIN_PWD_SALT',
  ADMIN_PWD_CHANGED: 'NGJH_ADMIN_PWD_CHANGED',
  TEACHER_PASSCODE: 'NGJH_TEACHER_PASSCODE',
  SPREADSHEET_ID: 'NGJH_SPREADSHEET_ID',
  DRIVE_FOLDER_ID: 'NGJH_DRIVE_FOLDER_ID',
  ADMIN_WHITELIST: 'NGJH_ADMIN_WHITELIST',
  ALLOWED_DOMAIN: 'NGJH_ALLOWED_DOMAIN',
  DEFAULT_ADMIN_PASSWORD: 'NGJH_DEFAULT_ADMIN_PASSWORD'
};

function getConfigSpreadsheetId() {
  const fromProp = PropertiesService.getScriptProperties().getProperty(PROP_KEYS.SPREADSHEET_ID);
  return (fromProp && fromProp.trim()) || CONFIG.SPREADSHEET_ID;
}

function getConfigDriveFolderId() {
  const fromProp = PropertiesService.getScriptProperties().getProperty(PROP_KEYS.DRIVE_FOLDER_ID);
  return (fromProp && fromProp.trim()) || CONFIG.DRIVE_FOLDER_ID;
}

function getConfigAllowedDomain() {
  const fromProp = PropertiesService.getScriptProperties().getProperty(PROP_KEYS.ALLOWED_DOMAIN);
  return ((fromProp && fromProp.trim()) || CONFIG.ALLOWED_DOMAIN).toLowerCase();
}

function getConfigAdminWhitelist() {
  const fromProp = PropertiesService.getScriptProperties().getProperty(PROP_KEYS.ADMIN_WHITELIST);
  if (fromProp && fromProp.trim()) {
    return fromProp.split(/[,，;\s]+/).map(s => s.trim().toLowerCase()).filter(Boolean);
  }
  return CONFIG.ADMIN_WHITELIST.map(s => s.toLowerCase());
}

function getDefaultAdminPassword() {
  const fromProp = PropertiesService.getScriptProperties().getProperty(PROP_KEYS.DEFAULT_ADMIN_PASSWORD);
  return (fromProp && fromProp.trim()) || CONFIG.DEFAULT_ADMIN_PASSWORD;
}

// ==================== 試算表與工具函式 ====================
function getSpreadsheet() {
  const ssId = getConfigSpreadsheetId();
  if (ssId && ssId !== 'YOUR_SPREADSHEET_ID_HERE') {
    return SpreadsheetApp.openById(ssId);
  }
  return SpreadsheetApp.getActiveSpreadsheet();
}

function getOrCreateSheet(name, headers) {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(name);
  const finalHeaders = headers || CONFIG.SHEET_HEADERS[name] || [];
  if (!sheet) {
    sheet = ss.insertSheet(name);
    if (finalHeaders.length > 0) {
      sheet.appendRow(finalHeaders);
      sheet.getRange(1, 1, 1, finalHeaders.length).setFontWeight('bold').setBackground('#e2e8f0');
      sheet.setFrozenRows(1);
    }
  }
  return sheet;
}

// 確保既有「試卷與解答」工作表補齊新增的 2 個欄位標題（相容舊版試算表）
function ensureExamSheetColumns(sheet) {
  const headers = CONFIG.SHEET_HEADERS[CONFIG.SHEETS.EXAMS];
  const lastCol = sheet.getLastColumn();
  if (lastCol < headers.length) {
    const missing = headers.slice(lastCol);
    sheet.getRange(1, lastCol + 1, 1, missing.length).setValues([missing]).setFontWeight('bold').setBackground('#e2e8f0');
  }
}

// 解析單科試卷的題型設定（舊資料無欄位時預設為 MC 純選擇題）
function parseExamRowConfig(row) {
  const modeRaw = String(row[12] || '').trim().toUpperCase();
  const totalQ = Number(row[7] || 0);
  let examMode = (modeRaw === 'MANUAL' || modeRaw === 'HYBRID' || modeRaw === 'MC') ? modeRaw : (totalQ === 0 ? 'MANUAL' : 'MC');
  let manualMaxScore = Number(row[13] || 0);
  if (examMode === 'MANUAL' && manualMaxScore <= 0) manualMaxScore = 100;
  return {
    examId: row[0],
    semester: String(row[1]),
    grade: String(row[2]),
    domain: String(row[3]),
    subject: String(row[4]),
    fileId: String(row[5] || ''),
    previewUrl: String(row[6] || ''),
    totalQuestions: totalQ,
    correctAns: JSON.parse(row[8] || '[]'),
    pointsArr: JSON.parse(row[9] || '[]'),
    uploader: String(row[10] || ''),
    updatedAt: row[11],
    examMode,
    manualMaxScore
  };
}

// 驗證教師或管理員身分（共用給上傳試卷與手動登分）
function verifyTeacherOrAdmin(authPayload) {
  const sessionUser = getCurrentUserInfo();
  if (sessionUser.isTeacher) {
    return { ok: true, email: sessionUser.email, role: sessionUser.isAdmin ? 'admin' : 'teacher' };
  }
  const adminToken = (authPayload && authPayload.adminToken) || '';
  if (adminToken) {
    try {
      const adminSession = getAdminSession(adminToken, false);
      return { ok: true, email: adminSession.email, role: 'admin' };
    } catch (e) {
      // fallback to teacher email + passcode
    }
  }
  const teacherEmailInput = String((authPayload && authPayload.teacherEmail) || '').trim().toLowerCase();
  const teacherPasscodeInput = String((authPayload && authPayload.teacherPasscode) || '').trim();
  if (!isSchoolTeacherEmail(teacherEmailInput)) {
    return { ok: false, message: '權限不足：請輸入校內教師 Email（@ngjh.ntct.edu.tw）。' };
  }
  if (teacherPasscodeInput !== getTeacherPasscode()) {
    return { ok: false, message: '教師通行碼錯誤，請洽教務處確認。' };
  }
  return { ok: true, email: teacherEmailInput, role: 'teacher' };
}

// 計算單筆補考紀錄的各科分數與領域總分（支援純選擇、純非選、混合題型）
function computeDomainScoreResult(examList, answersBySubject) {
  const manualScoresMap = (answersBySubject && answersBySubject.__manualScores) || {};
  const scores = {};
  let totalScoreSum = 0;
  let subjectCount = 0;
  let hasPendingManual = false;

  examList.forEach(ex => {
    const stuAns = (answersBySubject && answersBySubject[ex.subject]) || [];
    let mcScore = 0;
    if (ex.examMode !== 'MANUAL') {
      for (let q = 0; q < ex.correctAns.length; q++) {
        const key = String(ex.correctAns[q] || '').toUpperCase().trim();
        const ans = String(stuAns[q] || '').toUpperCase().trim();
        const pt = Number(ex.pointsArr[q] || 0);
        if (key === '*' || (ans && key.includes(ans))) {
          mcScore += pt;
        }
      }
      mcScore = Math.round(mcScore * 100) / 100;
    }

    if (ex.examMode === 'MC') {
      scores[ex.subject] = mcScore;
      totalScoreSum += mcScore;
    } else {
      const rawManual = manualScoresMap[ex.subject];
      const hasManualVal = rawManual !== undefined && rawManual !== null && rawManual !== '' && !isNaN(Number(rawManual));
      if (!hasManualVal) {
        hasPendingManual = true;
        scores[ex.subject] = ex.examMode === 'HYBRID' ? `選擇${mcScore}+非選待批改` : '待批改';
      } else {
        const manualNum = Math.round(Number(rawManual) * 100) / 100;
        const combined = Math.round(((ex.examMode === 'HYBRID' ? mcScore : 0) + manualNum) * 100) / 100;
        scores[ex.subject] = combined;
        totalScoreSum += combined;
      }
    }
    subjectCount++;
  });

  if (hasPendingManual) {
    return { scores, domainScore: '待批改', isPass: '待人工批改', hasPendingManual: true };
  }
  const domainScore = subjectCount > 0 ? Math.round((totalScoreSum / subjectCount) * 100) / 100 : 0;
  const isPass = domainScore >= 60 ? '及格' : '不及格';
  return { scores, domainScore, isPass, hasPendingManual: false };
}

// 初始化所有工作表結構（第一次部署時可手動執行一次）
function initSystemSheets() {
  Object.keys(CONFIG.SHEETS).forEach(k => {
    const name = CONFIG.SHEETS[k];
    getOrCreateSheet(name, CONFIG.SHEET_HEADERS[name]);
  });
  return { success: true, message: '工作表初始化完成！' };
}

function doGet(e) {
  const template = HtmlService.createTemplateFromFile('Index');
  return template.evaluate()
    .setTitle('南崗國中 考科補考系統')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function sha256Hex(text) {
  const raw = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(text), Utilities.Charset.UTF_8);
  return raw.map(b => ('0' + ((b < 0 ? b + 256 : b).toString(16))).slice(-2)).join('');
}

function parseTaipeiDateTime(val) {
  if (!val) return null;
  if (val instanceof Date) return isNaN(val.getTime()) ? null : val;
  const s = String(val).trim();
  if (!s) return null;
  // 處理 datetime-local 格式 (YYYY-MM-DDTHH:mm)
  if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(s)) {
    return new Date(s + ':00+08:00');
  }
  const d = new Date(s);
  return isNaN(d.getTime()) ? null : d;
}

function isWhitelistedAdmin(email) {
  const lower = String(email || '').trim().toLowerCase();
  if (!lower) return false;
  return getConfigAdminWhitelist().includes(lower);
}

function isSchoolTeacherEmail(email) {
  const lower = String(email || '').trim().toLowerCase();
  if (!lower) return false;
  return isWhitelistedAdmin(lower) || lower.endsWith(getConfigAllowedDomain());
}

function getCurrentUserInfo() {
  let email = '';
  try {
    email = Session.getActiveUser().getEmail() || '';
  } catch (err) {
    email = '';
  }
  const isAdmin = isWhitelistedAdmin(email);
  const isTeacher = isSchoolTeacherEmail(email);
  return { email, isAdmin, isTeacher };
}

// ==================== 後台密碼與 Session 管理 ====================
function isAdminPasswordChanged() {
  const props = PropertiesService.getScriptProperties();
  return props.getProperty(PROP_KEYS.ADMIN_PWD_CHANGED) === 'true';
}

function verifyAdminPassword(password) {
  const pwd = String(password || '');
  const props = PropertiesService.getScriptProperties();
  const changed = props.getProperty(PROP_KEYS.ADMIN_PWD_CHANGED) === 'true';
  if (!changed) {
    return pwd === getDefaultAdminPassword();
  }
  const salt = props.getProperty(PROP_KEYS.ADMIN_PWD_SALT) || '';
  const storedHash = props.getProperty(PROP_KEYS.ADMIN_PWD_HASH) || '';
  return sha256Hex(salt + ':' + pwd) === storedHash;
}

function getTeacherPasscode() {
  const props = PropertiesService.getScriptProperties();
  return props.getProperty(PROP_KEYS.TEACHER_PASSCODE) || CONFIG.DEFAULT_TEACHER_PASSCODE;
}

function adminLogin(email, password) {
  const cleanEmail = String(email || '').trim().toLowerCase();
  if (!isWhitelistedAdmin(cleanEmail)) {
    return { success: false, message: '此 Email 不在教務管理員白名單內。' };
  }
  if (!verifyAdminPassword(password)) {
    return { success: false, message: '管理員密碼錯誤。' };
  }

  const mustChangePassword = !isAdminPasswordChanged();
  const token = Utilities.getUuid();
  const sessionData = {
    email: cleanEmail,
    mustChangePassword,
    createdAt: Date.now()
  };
  CacheService.getScriptCache().put('ADMIN_TOKEN_' + token, JSON.stringify(sessionData), CONFIG.SESSION_TTL_SEC);

  return {
    success: true,
    token,
    email: cleanEmail,
    mustChangePassword,
    message: mustChangePassword ? '登入成功！首次使用預設密碼，請立即更改密碼。' : '管理員登入成功！'
  };
}

function adminLogout(token) {
  if (token) {
    CacheService.getScriptCache().remove('ADMIN_TOKEN_' + token);
  }
  return { success: true };
}

function getAdminSession(token, allowPendingPwdChange) {
  if (!token) {
    throw new Error('請先登入教務管理後臺。');
  }
  const raw = CacheService.getScriptCache().get('ADMIN_TOKEN_' + token);
  if (!raw) {
    throw new Error('登入憑證已過期，請重新登入。');
  }
  const session = JSON.parse(raw);
  if (!isWhitelistedAdmin(session.email)) {
    throw new Error('帳號已移出管理員白名單。');
  }
  if (!allowPendingPwdChange && (session.mustChangePassword || !isAdminPasswordChanged())) {
    throw new Error('MUST_CHANGE_PASSWORD');
  }
  return session;
}

function changeAdminPassword(token, oldPassword, newPassword) {
  const session = getAdminSession(token, true);
  const oldPwd = String(oldPassword || '');
  const newPwd = String(newPassword || '').trim();

  if (!verifyAdminPassword(oldPwd)) {
    return { success: false, message: '目前密碼輸入錯誤。' };
  }
  if (newPwd.length < 6) {
    return { success: false, message: '新密碼長度至少需要 6 碼。' };
  }
  if (newPwd === getDefaultAdminPassword()) {
    return { success: false, message: '新密碼不可與預設密碼相同。' };
  }

  const salt = Utilities.getUuid();
  const hash = sha256Hex(salt + ':' + newPwd);
  const props = PropertiesService.getScriptProperties();
  props.setProperties({
    [PROP_KEYS.ADMIN_PWD_SALT]: salt,
    [PROP_KEYS.ADMIN_PWD_HASH]: hash,
    [PROP_KEYS.ADMIN_PWD_CHANGED]: 'true'
  });

  // 更新目前 Session 狀態
  session.mustChangePassword = false;
  CacheService.getScriptCache().put('ADMIN_TOKEN_' + token, JSON.stringify(session), CONFIG.SESSION_TTL_SEC);

  return { success: true, message: '管理員密碼已更新！現在可以進入管理後臺。' };
}

function updateTeacherPasscode(token, newPasscode) {
  getAdminSession(token, false);
  const code = String(newPasscode || '').trim();
  if (code.length < 4) {
    return { success: false, message: '教師上傳通行碼至少需要 4 碼。' };
  }
  PropertiesService.getScriptProperties().setProperty(PROP_KEYS.TEACHER_PASSCODE, code);
  return { success: true, message: '教師上傳通行碼已更新！' };
}

// ==================== 補考名單核對 ====================
function verifyStudentInRoster(studentId, studentName, verifyCode) {
  const cleanId = String(studentId || '').trim();
  const cleanName = String(studentName || '').trim();
  const cleanCode = String(verifyCode || '').trim();

  if (!/^[789]\d{4}$/.test(cleanId)) {
    return { ok: false, message: '班級座號格式錯誤，請輸入 5 碼數字（例：70105）。' };
  }
  if (!cleanName || !cleanCode) {
    return { ok: false, message: '請完整輸入班級座號、姓名與個人驗證碼。' };
  }

  const rosterSheet = getOrCreateSheet(CONFIG.SHEETS.ROSTER);
  const rData = rosterSheet.getDataRange().getValues();
  if (rData.length <= 1) {
    return { ok: false, message: '目前尚未匯入本學期補考名單，請洽教務處確認。' };
  }

  for (let i = 1; i < rData.length; i++) {
    const rowId = String(rData[i][0] || '').trim();
    const rowName = String(rData[i][1] || '').trim();
    const rowGrade = String(rData[i][2] || '').trim() || cleanId.charAt(0);
    const rowDomainsRaw = String(rData[i][3] || '').trim();
    const rowCode = String(rData[i][4] || '').trim();

    if (rowId === cleanId && rowName === cleanName) {
      if (rowCode.toLowerCase() !== cleanCode.toLowerCase()) {
        return { ok: false, message: '個人驗證碼錯誤，請確認後再試。' };
      }
      const allowedDomains = rowDomainsRaw
        ? rowDomainsRaw.split(/[,，、\s]+/).map(s => s.trim()).filter(Boolean)
        : [];
      return {
        ok: true,
        student: {
          id: rowId,
          name: rowName,
          grade: rowGrade,
          allowedDomains
        }
      };
    }
  }

  return { ok: false, message: '查無此補考學生資料，請確認班級座號與姓名是否正確。' };
}

// ==================== 教師端：上傳試卷與 Key 答案（支援純選擇／純非選／混合） ====================
function uploadExamData(payload) {
  const auth = verifyTeacherOrAdmin(payload);
  if (!auth.ok) {
    return { success: false, message: auth.message };
  }
  const uploaderEmail = auth.email;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return { success: false, message: '系統忙碌中，請稍後再試一次。' };
  }

  try {
    const {
      semester, grade, domain, subject,
      examMode = 'MC', manualMaxScore = 0,
      totalQuestions = 0, answers = [], points = [],
      fileName, fileBase64, mimeType
    } = payload;

    const cleanMode = (examMode === 'MANUAL' || examMode === 'HYBRID') ? examMode : 'MC';
    const cleanManualMax = cleanMode === 'MC' ? 0 : (Number(manualMaxScore) > 0 ? Number(manualMaxScore) : 100);
    const cleanTotalQ = cleanMode === 'MANUAL' ? 0 : Number(totalQuestions || 0);
    const cleanAnswers = cleanMode === 'MANUAL' ? [] : answers;
    const cleanPoints = cleanMode === 'MANUAL' ? [] : points;

    if (!semester || !grade || !domain || !subject || !fileBase64) {
      return { success: false, message: '缺少必要欄位或 PDF 檔案。' };
    }
    if (cleanMode !== 'MANUAL' && (!Array.isArray(cleanAnswers) || cleanAnswers.length === 0 || cleanAnswers.length !== cleanTotalQ)) {
      return { success: false, message: '選擇題答案題數與總題數不相符。' };
    }

    let folder;
    const driveFolderId = getConfigDriveFolderId();
    if (driveFolderId && driveFolderId !== 'YOUR_DRIVE_FOLDER_ID_HERE') {
      folder = DriveApp.getFolderById(driveFolderId);
    } else {
      folder = DriveApp.getRootFolder();
    }

    const decoded = Utilities.base64Decode(fileBase64);
    const stdFileName = `${semester}_${grade}年級_${domain}_${subject}_${fileName}`;
    const blob = Utilities.newBlob(decoded, mimeType || 'application/pdf', stdFileName);
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const fileId = file.getId();
    const previewUrl = `https://drive.google.com/file/d/${fileId}/preview`;

    const sheet = getOrCreateSheet(CONFIG.SHEETS.EXAMS);
    ensureExamSheetColumns(sheet);
    const data = sheet.getDataRange().getValues();
    const examId = `${semester}_${grade}_${domain}_${subject}`;
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');

    let updatedRow = -1;
    let oldFileId = '';
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === examId) {
        updatedRow = i + 1;
        oldFileId = String(data[i][5] || '');
        break;
      }
    }

    const rowData = [
      examId, semester, String(grade), domain, subject, fileId, previewUrl,
      cleanTotalQ, JSON.stringify(cleanAnswers), JSON.stringify(cleanPoints),
      uploaderEmail, nowStr, cleanMode, cleanManualMax
    ];

    if (updatedRow > 0) {
      sheet.getRange(updatedRow, 1, 1, rowData.length).setValues([rowData]);
      if (oldFileId && oldFileId !== fileId) {
        try {
          DriveApp.getFileById(oldFileId).setTrashed(true);
        } catch (trashErr) {}
      }
    } else {
      sheet.appendRow(rowData);
    }

    const modeLabel = cleanMode === 'MANUAL' ? '（純非選・紙本作答）' : (cleanMode === 'HYBRID' ? '（選擇＋非選混合）' : '（純選擇題）');
    return {
      success: true,
      message: `${grade}年級【${subject}】試卷${modeLabel}已儲存！`,
      examId,
      fileName: stdFileName
    };
  } catch (err) {
    return { success: false, message: '上傳失敗：' + err.toString() };
  } finally {
    lock.releaseLock();
  }
}

// ==================== 學生端：取得可補考狀態（含名單核對與伺服器時間閘門） ====================
function getStudentExamPortal(studentId, studentName, verifyCode) {
  const auth = verifyStudentInRoster(studentId, studentName, verifyCode);
  if (!auth.ok) {
    return { success: false, message: auth.message };
  }

  const student = auth.student;
  const scheduleSheet = getOrCreateSheet(CONFIG.SHEETS.SCHEDULE);
  const examSheet = getOrCreateSheet(CONFIG.SHEETS.EXAMS);
  const recordSheet = getOrCreateSheet(CONFIG.SHEETS.RECORDS);

  const now = new Date();
  const sData = scheduleSheet.getDataRange().getValues();
  const eData = examSheet.getDataRange().getValues();
  const rData = recordSheet.getDataRange().getValues();

  // 以班級座號為主比對已交卷紀錄（並保留成績明細供學生端查詢）
  const submittedMap = new Map();
  for (let i = 1; i < rData.length; i++) {
    if (String(rData[i][1]).trim() === student.id) {
      const rKey = `${rData[i][5]}_${rData[i][3]}_${rData[i][4]}`;
      let parsedScores = {};
      try { parsedScores = JSON.parse(rData[i][7] || '{}'); } catch (_) {}
      submittedMap.set(rKey, {
        scores: parsedScores,
        domainScore: rData[i][8],
        isPass: String(rData[i][9] || ''),
        submittedAt: rData[i][10] instanceof Date
          ? Utilities.formatDate(rData[i][10], 'Asia/Taipei', 'yyyy-MM-dd HH:mm')
          : String(rData[i][10] || '')
      });
    }
  }

  const portalList = [];
  for (let i = 1; i < sData.length; i++) {
    const [schId, semester, grade, domain, startTimeRaw, endTimeRaw, forceStatus] = sData[i];
    if (String(grade).trim() !== student.grade) continue;

    // 若補考名單有指定該生需補考領域，僅顯示該生需補考的領域
    if (student.allowedDomains.length > 0 && !student.allowedDomains.includes(String(domain).trim())) {
      continue;
    }

    const startTime = parseTaipeiDateTime(startTimeRaw);
    const endTime = parseTaipeiDateTime(endTimeRaw);
    const key = `${semester}_${grade}_${domain}`;

    let status = 'LOCKED';
    let remainingSec = 0;
    const submittedResult = submittedMap.get(key) || null;

    if (submittedResult) {
      status = 'SUBMITTED';
    } else if (forceStatus === '強制關閉') {
      status = 'LOCKED';
    } else if (forceStatus === '強制開啟') {
      status = 'OPEN';
      remainingSec = endTime && endTime > now ? Math.floor((endTime - now) / 1000) : 2100;
    } else {
      if (startTime && now < startTime) {
        status = 'LOCKED';
      } else if (endTime && now > endTime) {
        status = 'ENDED';
      } else if (startTime && endTime && now >= startTime && now <= endTime) {
        status = 'OPEN';
        remainingSec = Math.floor((endTime - now) / 1000);
      }
    }

    const subjects = [];
    if (status === 'OPEN') {
      for (let j = 1; j < eData.length; j++) {
        if (String(eData[j][1]) === String(semester) && String(eData[j][2]) === String(grade) && String(eData[j][3]) === String(domain)) {
          const ex = parseExamRowConfig(eData[j]);
          subjects.push({
            subject: ex.subject,
            previewUrl: ex.previewUrl,
            totalQuestions: ex.totalQuestions,
            examMode: ex.examMode,
            manualMaxScore: ex.manualMaxScore
          });
        }
      }
    }

    portalList.push({
      semester: String(semester),
      grade: String(grade),
      domain: String(domain),
      startTimeStr: startTime ? Utilities.formatDate(startTime, 'Asia/Taipei', 'yyyy-MM-dd HH:mm') : '未設定',
      endTimeStr: endTime ? Utilities.formatDate(endTime, 'Asia/Taipei', 'yyyy-MM-dd HH:mm') : '未設定',
      status,
      remainingSec,
      subjects,
      result: submittedResult
    });
  }

  return {
    success: true,
    serverTime: Utilities.formatDate(now, 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss'),
    studentGrade: student.grade,
    allowedDomains: student.allowedDomains,
    portalList
  };
}

// ==================== 學生端：交卷與自動計分（含鎖定、名單與時間重驗） ====================
function submitStudentExam(payload) {
  const { studentId, studentName, verifyCode, grade, domain, semester, answersBySubject } = payload;

  // 1. 重驗學生名單與驗證碼
  const auth = verifyStudentInRoster(studentId, studentName, verifyCode);
  if (!auth.ok) {
    return { success: false, message: auth.message };
  }
  const student = auth.student;
  if (student.allowedDomains.length > 0 && !student.allowedDomains.includes(String(domain))) {
    return { success: false, message: '您不需要補考此領域。' };
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return { success: false, message: '交卷人數較多，系統忙碌中，請稍候 3 秒再點擊一次繳交！' };
  }

  try {
    const scheduleSheet = getOrCreateSheet(CONFIG.SHEETS.SCHEDULE);
    const examSheet = getOrCreateSheet(CONFIG.SHEETS.EXAMS);
    const recordSheet = getOrCreateSheet(CONFIG.SHEETS.RECORDS);

    // 2. 檢查是否已重複交卷
    const rData = recordSheet.getDataRange().getValues();
    for (let i = 1; i < rData.length; i++) {
      if (
        String(rData[i][1]).trim() === student.id &&
        String(rData[i][3]).trim() === String(grade) &&
        String(rData[i][4]).trim() === String(domain) &&
        String(rData[i][5]).trim() === String(semester)
      ) {
        return { success: false, message: '您已經繳交過此領域的補考試卷，不可重複交卷！' };
      }
    }

    // 3. 檢查排程閘門（容許 2 分鐘網路交卷緩衝）
    const now = new Date();
    const graceMs = 120 * 1000;
    const sData = scheduleSheet.getDataRange().getValues();
    let scheduleValid = false;
    for (let i = 1; i < sData.length; i++) {
      const [, sSem, sGrade, sDomain, startRaw, endRaw, forceStatus] = sData[i];
      if (String(sSem) === String(semester) && String(sGrade) === String(grade) && String(sDomain) === String(domain)) {
        if (forceStatus === '強制關閉') {
          return { success: false, message: '此補考已被管理員關閉，無法交卷。' };
        }
        if (forceStatus === '強制開啟') {
          scheduleValid = true;
        } else {
          const st = parseTaipeiDateTime(startRaw);
          const ed = parseTaipeiDateTime(endRaw);
          if (st && ed && now >= st && now.getTime() <= ed.getTime() + graceMs) {
            scheduleValid = true;
          }
        }
        break;
      }
    }
    if (!scheduleValid) {
      return { success: false, message: '目前不在該領域的補考開放時段內，無法交卷。' };
    }

    // 4. 自動計分（含純非選與混合題型待批改處理）
    const eData = examSheet.getDataRange().getValues();
    const examList = [];
    for (let i = 1; i < eData.length; i++) {
      if (String(eData[i][1]) === String(semester) && String(eData[i][2]) === String(grade) && String(eData[i][3]) === String(domain)) {
        examList.push(parseExamRowConfig(eData[i]));
      }
    }

    const cleanAnswersObj = Object.assign({}, answersBySubject || {});
    delete cleanAnswersObj.__manualScores; // 禁止學生端自行注入人工分數

    const { scores, domainScore, isPass, hasPendingManual } = computeDomainScoreResult(examList, cleanAnswersObj);
    const nowStr = Utilities.formatDate(now, 'Asia/Taipei', 'yyyy-MM-dd HH:mm:ss');
    const recordId = `${semester}_${grade}_${domain}_${student.id}_${Date.now()}`;

    recordSheet.appendRow([
      recordId, student.id, student.name, String(grade), String(domain), String(semester),
      JSON.stringify(cleanAnswersObj), JSON.stringify(scores), domainScore, isPass, nowStr, ''
    ]);

    return { success: true, message: '試卷已成功繳交！', domainScore, isPass, scores, hasPendingManual };
  } catch (err) {
    return { success: false, message: '交卷發生錯誤：' + err.toString() };
  } finally {
    lock.releaseLock();
  }
}

// ==================== 後台管理員 API（白名單 + 密碼 Token 驗證） ====================
function getAdminDashboardData(token) {
  const session = getAdminSession(token, false);
  const sData = getOrCreateSheet(CONFIG.SHEETS.SCHEDULE).getDataRange().getValues();
  const rData = getOrCreateSheet(CONFIG.SHEETS.RECORDS).getDataRange().getValues();
  const eData = getOrCreateSheet(CONFIG.SHEETS.EXAMS).getDataRange().getValues();
  const rosterData = getOrCreateSheet(CONFIG.SHEETS.ROSTER).getDataRange().getValues();

  const schedules = [];
  for (let i = 1; i < sData.length; i++) {
    const st = parseTaipeiDateTime(sData[i][4]);
    const ed = parseTaipeiDateTime(sData[i][5]);
    schedules.push({
      row: i + 1,
      schId: sData[i][0],
      semester: String(sData[i][1]),
      grade: String(sData[i][2]),
      domain: String(sData[i][3]),
      startTime: st ? Utilities.formatDate(st, 'Asia/Taipei', "yyyy-MM-dd'T'HH:mm") : '',
      endTime: ed ? Utilities.formatDate(ed, 'Asia/Taipei', "yyyy-MM-dd'T'HH:mm") : '',
      forceStatus: sData[i][6] || '自動'
    });
  }

  const uploadedExams = [];
  for (let i = 1; i < eData.length; i++) {
    const ex = parseExamRowConfig(eData[i]);
    uploadedExams.push({
      examId: ex.examId,
      semester: ex.semester,
      grade: ex.grade,
      domain: ex.domain,
      subject: ex.subject,
      totalQuestions: ex.totalQuestions,
      examMode: ex.examMode,
      manualMaxScore: ex.manualMaxScore,
      uploader: ex.uploader,
      updatedAt: ex.updatedAt ? (ex.updatedAt instanceof Date ? Utilities.formatDate(ex.updatedAt, 'Asia/Taipei', 'yyyy-MM-dd HH:mm') : String(ex.updatedAt)) : ''
    });
  }

  let pendingManualCount = 0;
  const gradeRecords = [];
  for (let i = 1; i < rData.length; i++) {
    const isPass = String(rData[i][9] || '');
    if (isPass === '待人工批改') pendingManualCount++;
    let scoresSummary = '';
    try {
      const obj = JSON.parse(rData[i][7] || '{}');
      scoresSummary = Object.keys(obj).map(k => `${k}:${obj[k]}`).join(' / ');
    } catch (_) {
      scoresSummary = String(rData[i][7] || '');
    }
    gradeRecords.push({
      recordId: String(rData[i][0] || ''),
      studentId: String(rData[i][1] || ''),
      studentName: String(rData[i][2] || ''),
      grade: String(rData[i][3] || ''),
      domain: String(rData[i][4] || ''),
      semester: String(rData[i][5] || ''),
      scoresSummary,
      domainScore: rData[i][8],
      isPass,
      submittedAt: rData[i][10] instanceof Date
        ? Utilities.formatDate(rData[i][10], 'Asia/Taipei', 'yyyy-MM-dd HH:mm')
        : String(rData[i][10] || ''),
      note: String(rData[i][11] || '')
    });
  }

  const rosterPreview = [];
  for (let i = 1; i < rosterData.length && rosterPreview.length < 100; i++) {
    const id = String(rosterData[i][0] || '').trim();
    const name = String(rosterData[i][1] || '').trim();
    if (!id && !name) continue;
    rosterPreview.push({
      studentId: id,
      studentName: name,
      grade: String(rosterData[i][2] || '').trim(),
      domains: String(rosterData[i][3] || '').trim(),
      hasCode: !!String(rosterData[i][4] || '').trim()
    });
  }

  return {
    success: true,
    adminEmail: session.email,
    teacherPasscode: getTeacherPasscode(),
    schedules,
    uploadedExams,
    rosterPreview,
    gradeRecords,
    totalSubmissions: Math.max(0, rData.length - 1),
    totalExamsUploaded: Math.max(0, eData.length - 1),
    totalRosterStudents: Math.max(0, rosterData.length - 1),
    pendingManualCount
  };
}

function uploadRosterData(token, payload) {
  getAdminSession(token, false);
  const { rows, mode } = payload || {};
  if (!Array.isArray(rows) || rows.length === 0) {
    return { success: false, message: '沒有可匯入的補考名單資料。' };
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return { success: false, message: '系統忙碌中，請稍後再試。' };
  }

  try {
    const sheet = getOrCreateSheet(CONFIG.SHEETS.ROSTER);
    const headers = CONFIG.SHEET_HEADERS[CONFIG.SHEETS.ROSTER];

    // 整理與過濾傳入資料
    const cleanedMap = new Map();
    let skippedCount = 0;
    rows.forEach(r => {
      const id = String(r.studentId || '').trim();
      const name = String(r.studentName || '').trim();
      const grade = String(r.grade || '').trim() || (id ? id.charAt(0) : '');
      const domains = String(r.domains || '').trim();
      const code = String(r.verifyCode || '').trim();
      if (!/^[789]\d{4}$/.test(id) || !name || !code) {
        skippedCount++;
        return;
      }
      cleanedMap.set(id, [id, name, grade, domains, code]);
    });

    if (cleanedMap.size === 0) {
      return { success: false, message: '所有資料皆不符合格式（須包含 5 碼班級座號、姓名、個人驗證碼）。' };
    }

    let finalRows = [];
    if (mode === 'merge') {
      const existing = sheet.getDataRange().getValues();
      const merged = new Map();
      for (let i = 1; i < existing.length; i++) {
        const eid = String(existing[i][0] || '').trim();
        if (!eid) continue;
        merged.set(eid, [
          eid,
          String(existing[i][1] || '').trim(),
          String(existing[i][2] || '').trim(),
          String(existing[i][3] || '').trim(),
          String(existing[i][4] || '').trim()
        ]);
      }
      cleanedMap.forEach((val, key) => merged.set(key, val));
      finalRows = Array.from(merged.values());
    } else {
      finalRows = Array.from(cleanedMap.values());
    }

    // 清空舊內容並重寫標題與名單（將班級座號與驗證碼設為純文字避免去零）
    sheet.clearContents();
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#e2e8f0');
    sheet.setFrozenRows(1);

    const dataRange = sheet.getRange(2, 1, finalRows.length, headers.length);
    dataRange.setNumberFormat('@');
    dataRange.setValues(finalRows);

    const skipHint = skippedCount > 0 ? `（已略過 ${skippedCount} 筆格式不完整列）` : '';
    return {
      success: true,
      message: `補考名單匯入成功！目前共 ${finalRows.length} 位學生${skipHint}。`,
      totalRosterStudents: finalRows.length
    };
  } catch (err) {
    return { success: false, message: '補考名單匯入失敗：' + err.toString() };
  } finally {
    lock.releaseLock();
  }
}

function updateSchedule(token, payload) {
  getAdminSession(token, false);
  const { semester, grade, domain, startTime, endTime, forceStatus } = payload;

  const stDate = parseTaipeiDateTime(startTime);
  const edDate = parseTaipeiDateTime(endTime);
  if (forceStatus === '自動' && (!stDate || !edDate)) {
    return { success: false, message: '「依時間自動」模式必須填寫完整的開始與結束時間。' };
  }
  if (stDate && edDate && stDate >= edDate) {
    return { success: false, message: '結束時間必須晚於開始時間！' };
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return { success: false, message: '系統忙碌中，請稍後再試。' };
  }

  try {
    const sheet = getOrCreateSheet(CONFIG.SHEETS.SCHEDULE);
    const data = sheet.getDataRange().getValues();
    const schId = `${semester}_${grade}_${domain}`;

    let foundRow = -1;
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === schId) {
        foundRow = i + 1;
        break;
      }
    }

    const rowValues = [schId, String(semester), String(grade), String(domain), stDate || '', edDate || '', forceStatus || '自動'];
    if (foundRow > 0) {
      sheet.getRange(foundRow, 1, 1, rowValues.length).setValues([rowValues]);
    } else {
      sheet.appendRow(rowValues);
    }
    return { success: true, message: `${grade}年級【${domain}】排程已更新！` };
  } finally {
    lock.releaseLock();
  }
}

function batchRecalculateScores(token) {
  getAdminSession(token, false);

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return { success: false, message: '系統忙碌中，請稍後再試。' };
  }

  try {
    const examSheet = getOrCreateSheet(CONFIG.SHEETS.EXAMS);
    const recordSheet = getOrCreateSheet(CONFIG.SHEETS.RECORDS);

    const eData = examSheet.getDataRange().getValues();
    const rData = recordSheet.getDataRange().getValues();

    if (rData.length <= 1) {
      return { success: true, message: '目前沒有任何作答紀錄需要重算。' };
    }

    const examMap = {};
    for (let i = 1; i < eData.length; i++) {
      const ex = parseExamRowConfig(eData[i]);
      const key = `${ex.semester}_${ex.grade}_${ex.domain}`;
      if (!examMap[key]) examMap[key] = [];
      examMap[key].push(ex);
    }

    const outputRows = [];
    let updatedCount = 0;

    for (let i = 1; i < rData.length; i++) {
      const grade = String(rData[i][3]);
      const domain = String(rData[i][4]);
      const semester = String(rData[i][5]);
      const answersBySubject = JSON.parse(rData[i][6] || '{}');
      const examList = examMap[`${semester}_${grade}_${domain}`] || [];

      if (examList.length === 0) {
        outputRows.push([rData[i][7], rData[i][8], rData[i][9]]);
        continue;
      }

      const { scores, domainScore, isPass } = computeDomainScoreResult(examList, answersBySubject);
      outputRows.push([JSON.stringify(scores), domainScore, isPass]);
      updatedCount++;
    }

    // 整批寫回試算表（大幅提升效能）
    recordSheet.getRange(2, 8, outputRows.length, 3).setValues(outputRows);

    return { success: true, message: `批次重算完成！共更新 ${updatedCount} 筆補考紀錄。` };
  } finally {
    lock.releaseLock();
  }
}

// ==================== 教師／管理員：紙本非選題線上登分 API ====================
function getManualGradingRecords(authPayload) {
  const auth = verifyTeacherOrAdmin(authPayload);
  if (!auth.ok) {
    return { success: false, message: auth.message };
  }

  const examSheet = getOrCreateSheet(CONFIG.SHEETS.EXAMS);
  const recordSheet = getOrCreateSheet(CONFIG.SHEETS.RECORDS);
  const eData = examSheet.getDataRange().getValues();
  const rData = recordSheet.getDataRange().getValues();

  // 找出所有含非選擇題（MANUAL / HYBRID）的領域試卷
  const examMap = {};
  for (let i = 1; i < eData.length; i++) {
    const ex = parseExamRowConfig(eData[i]);
    const key = `${ex.semester}_${ex.grade}_${ex.domain}`;
    if (!examMap[key]) examMap[key] = [];
    examMap[key].push(ex);
  }

  const items = [];
  for (let i = 1; i < rData.length; i++) {
    const recordId = String(rData[i][0] || '');
    const studentId = String(rData[i][1] || '');
    const studentName = String(rData[i][2] || '');
    const grade = String(rData[i][3] || '');
    const domain = String(rData[i][4] || '');
    const semester = String(rData[i][5] || '');
    const answersBySubject = JSON.parse(rData[i][6] || '{}');
    const domainScore = rData[i][8];
    const isPass = String(rData[i][9] || '');
    const submittedAt = rData[i][10] instanceof Date
      ? Utilities.formatDate(rData[i][10], 'Asia/Taipei', 'yyyy-MM-dd HH:mm')
      : String(rData[i][10] || '');
    const note = String(rData[i][11] || '');

    const examList = examMap[`${semester}_${grade}_${domain}`] || [];
    const manualExams = examList.filter(ex => ex.examMode === 'MANUAL' || ex.examMode === 'HYBRID');
    if (manualExams.length === 0) continue;

    const manualScoresMap = answersBySubject.__manualScores || {};
    const manualSubjects = manualExams.map(ex => {
      // 若為混合題型，計算選擇題得分供老師參考
      let mcScore = 0;
      if (ex.examMode === 'HYBRID') {
        const stuAns = answersBySubject[ex.subject] || [];
        for (let q = 0; q < ex.correctAns.length; q++) {
          const k = String(ex.correctAns[q] || '').toUpperCase().trim();
          const a = String(stuAns[q] || '').toUpperCase().trim();
          const pt = Number(ex.pointsArr[q] || 0);
          if (k === '*' || (a && k.includes(a))) mcScore += pt;
        }
        mcScore = Math.round(mcScore * 100) / 100;
      }
      const curManual = manualScoresMap[ex.subject];
      return {
        subject: ex.subject,
        examMode: ex.examMode,
        manualMaxScore: ex.manualMaxScore,
        mcScore,
        manualScore: (curManual !== undefined && curManual !== null && curManual !== '') ? Number(curManual) : ''
      };
    });

    items.push({
      recordId,
      studentId,
      studentName,
      grade,
      domain,
      semester,
      domainScore,
      isPass,
      submittedAt,
      note,
      manualSubjects
    });
  }

  return { success: true, graderEmail: auth.email, items };
}

function saveManualGrade(payload) {
  const auth = verifyTeacherOrAdmin(payload);
  if (!auth.ok) {
    return { success: false, message: auth.message };
  }

  const { recordId, manualScores, note } = payload || {};
  if (!recordId || !manualScores || typeof manualScores !== 'object') {
    return { success: false, message: '缺少紀錄 ID 或分數資料。' };
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    return { success: false, message: '系統忙碌中，請稍後再試。' };
  }

  try {
    const examSheet = getOrCreateSheet(CONFIG.SHEETS.EXAMS);
    const recordSheet = getOrCreateSheet(CONFIG.SHEETS.RECORDS);
    const eData = examSheet.getDataRange().getValues();
    const rData = recordSheet.getDataRange().getValues();

    let targetRowIdx = -1;
    for (let i = 1; i < rData.length; i++) {
      if (String(rData[i][0]) === String(recordId)) {
        targetRowIdx = i;
        break;
      }
    }
    if (targetRowIdx < 0) {
      return { success: false, message: '找不到該筆補考紀錄。' };
    }

    const grade = String(rData[targetRowIdx][3]);
    const domain = String(rData[targetRowIdx][4]);
    const semester = String(rData[targetRowIdx][5]);
    const answersBySubject = JSON.parse(rData[targetRowIdx][6] || '{}');

    const examList = [];
    for (let i = 1; i < eData.length; i++) {
      if (String(eData[i][1]) === semester && String(eData[i][2]) === grade && String(eData[i][3]) === domain) {
        examList.push(parseExamRowConfig(eData[i]));
      }
    }

    // 驗證分數範圍並寫入 __manualScores
    const mergedManual = Object.assign({}, answersBySubject.__manualScores || {});
    for (const subj in manualScores) {
      const val = manualScores[subj];
      if (val === '' || val === null || val === undefined) continue;
      const num = Number(val);
      const exCfg = examList.find(e => e.subject === subj);
      const maxAllow = exCfg ? exCfg.manualMaxScore : 100;
      if (isNaN(num) || num < 0 || num > maxAllow) {
        return { success: false, message: `【${subj}】非選分數須介於 0 ~ ${maxAllow} 分之間。` };
      }
      mergedManual[subj] = Math.round(num * 100) / 100;
    }
    answersBySubject.__manualScores = mergedManual;

    const { scores, domainScore, isPass } = computeDomainScoreResult(examList, answersBySubject);
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HH:mm');
    const finalNote = note !== undefined && note !== ''
      ? String(note).trim()
      : `${auth.email} 於 ${nowStr} 登分`;

    recordSheet.getRange(targetRowIdx + 1, 7, 1, 4).setValues([[
      JSON.stringify(answersBySubject),
      JSON.stringify(scores),
      domainScore,
      isPass
    ]]);
    recordSheet.getRange(targetRowIdx + 1, 12).setValue(finalNote);

    return {
      success: true,
      message: `分數已儲存！領域總分：${domainScore}（${isPass}）`,
      domainScore,
      isPass,
      scores
    };
  } catch (err) {
    return { success: false, message: '登分失敗：' + err.toString() };
  } finally {
    lock.releaseLock();
  }
}
