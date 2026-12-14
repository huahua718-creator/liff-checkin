// ==========================================
// 🚀 核心加速：GAS CacheService 記憶體快取 (快取 20 分鐘)
// ==========================================
const CACHE_TTL_SECONDS = 1200; // 快取存活時間：20 分鐘

function getAppCache() {
  return CacheService.getScriptCache();
}

// 1. 教師主名單快取
function getCachedTeachers() {
  const cache = getAppCache();
  const cached = cache.get("CACHE_TEACHER_LIST");
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (e) {}
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const teacherSheet = ss.getSheetByName("教師主名單");
  if (!teacherSheet) return [];
  const data = teacherSheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const name = row[0] ? row[0].toString().trim() : "";
    if (!name) continue;
    let idCode = row[1] !== undefined && row[1] !== null ? row[1].toString().trim() : "";
    if (idCode.length > 0 && idCode.length < 3) idCode = idCode.padStart(3, '0');
    list.push({
      rowIndex: i + 1,
      name: name,
      idCode: idCode,
      lineUserId: row[2] ? row[2].toString().trim() : "",
      status: row[3] ? row[3].toString().trim() : "",
      group: row[5] ? row[5].toString().trim() : ""
    });
  }

  try {
    const jsonStr = JSON.stringify(list);
    if (jsonStr.length < 100000) {
      cache.put("CACHE_TEACHER_LIST", jsonStr, CACHE_TTL_SECONDS);
    }
  } catch (e) {
    Logger.log("教師快取寫入失敗：" + e);
  }
  return list;
}

function clearTeacherCache() {
  try {
    getAppCache().remove("CACHE_TEACHER_LIST");
  } catch (e) {}
}

// 2. 會議地點與時間設定快取
function getCachedMeetings() {
  const cache = getAppCache();
  const cached = cache.get("CACHE_MEETING_SETTINGS");
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (e) {}
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("會議地點與時間設定");
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  const meetings = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0] && row[0] !== 0) continue;
    const rawMode = row[8] ? row[8].toString().trim() : "純QR";
    const checkInMode = ["純QR", "GPS自動", "GPS+QR備援", "QR+GPS雙重"].includes(rawMode) ? rawMode : "純QR";
    const lat = (row[9] !== "" && row[9] !== undefined && row[9] !== null && !isNaN(Number(row[9]))) ? Number(row[9]) : null;
    const lng = (row[10] !== "" && row[10] !== undefined && row[10] !== null && !isNaN(Number(row[10]))) ? Number(row[10]) : null;
    const radius = (row[11] !== "" && row[11] !== undefined && row[11] !== null && !isNaN(Number(row[11])) && Number(row[11]) > 0) ? Number(row[11]) : 100;

    meetings.push({
      rowIndex: i + 1,
      name: row[0] ? row[0].toString().trim() : "",
      dateRule: row[1] instanceof Date ? Utilities.formatDate(row[1], "Asia/Taipei", "yyyy/MM/dd") : (row[1] ? row[1].toString().trim() : ""),
      startTime: row[2] instanceof Date ? Utilities.formatDate(row[2], "Asia/Taipei", "HH:mm") : (row[2] ? row[2].toString().trim() : ""),
      endTime: row[3] instanceof Date ? Utilities.formatDate(row[3], "Asia/Taipei", "HH:mm") : (row[3] ? row[3].toString().trim() : ""),
      passcode: row[4] ? row[4].toString().trim() : "",
      status: row[5] ? row[5].toString().trim() : "停用",
      target: row[6] ? row[6].toString().trim() : "全體",
      meetingAdmins: row[7] ? row[7].toString().trim() : "",
      checkInMode: checkInMode,
      lat: lat,
      lng: lng,
      radius: radius
    });
  }

  try {
    const jsonStr = JSON.stringify(meetings);
    if (jsonStr.length < 100000) {
      cache.put("CACHE_MEETING_SETTINGS", jsonStr, CACHE_TTL_SECONDS);
    }
  } catch (e) {
    Logger.log("會議快取寫入失敗：" + e);
  }
  return meetings;
}

function clearMeetingCache() {
  try {
    getAppCache().remove("CACHE_MEETING_SETTINGS");
  } catch (e) {}
}

// 3. 管理員名單快取
function getCachedSystemAdmins() {
  const cache = getAppCache();
  const cached = cache.get("CACHE_SYSTEM_ADMINS");
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (e) {}
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const adminSheet = ss.getSheetByName("管理員名單");
  if (!adminSheet) return [];
  const adminData = adminSheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < adminData.length; i++) {
    if (adminData[i][1]) {
      list.push(adminData[i][1].toString().trim());
    }
  }
  try {
    cache.put("CACHE_SYSTEM_ADMINS", JSON.stringify(list), CACHE_TTL_SECONDS);
  } catch (e) {}
  return list;
}

function clearAdminCache() {
  try {
    getAppCache().remove("CACHE_SYSTEM_ADMINS");
  } catch (e) {}
}

// 4. 系統參數快取
function getCachedSystemSettings() {
  const cache = getAppCache();
  const cached = cache.get("CACHE_SYSTEM_SETTINGS");
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (e) {}
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("系統參數") || ss.getSheetByName("系統參數與聯絡設定");
  const settings = {};
  if (sheet) {
    const data = sheet.getDataRange().getValues();
    for (let i = 0; i < data.length; i++) {
      if (data[i][0]) {
        const key = data[i][0].toString().trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
        settings[key] = data[i][1] ? data[i][1].toString().trim() : "";
      }
    }
    if (!settings["ADMINCONTACTNAME"] && sheet.getRange("B1").getValue()) {
      settings["ADMINCONTACTNAME"] = sheet.getRange("B1").getValue().toString().trim();
    }
    if (!settings["ADMINCONTACTPHONE"] && sheet.getRange("B2").getValue()) {
      settings["ADMINCONTACTPHONE"] = sheet.getRange("B2").getValue().toString().trim();
    }
    if (!settings["LINECHANNELACCESSTOKEN"] && sheet.getRange("B3").getValue()) {
      settings["LINECHANNELACCESSTOKEN"] = sheet.getRange("B3").getValue().toString().trim();
    }
  }
  try {
    cache.put("CACHE_SYSTEM_SETTINGS", JSON.stringify(settings), CACHE_TTL_SECONDS);
  } catch (e) {}
  return settings;
}

function clearSettingsCache() {
  try {
    getAppCache().remove("CACHE_SYSTEM_SETTINGS");
  } catch (e) {}
}

// 5. 清除全部快取 (提供給試算表管理員選單點擊使用)
function clearAllSystemCaches() {
  clearTeacherCache();
  clearMeetingCache();
  clearAdminCache();
  clearSettingsCache();
  SpreadsheetApp.getActiveSpreadsheet().toast("系統快取已全部清除，下次連線將重新載入試算表最新資料！", "🔄 快取清除完成", 5);
}

// ==========================================
// API 主路由 ( doGet / doPost ) - 相容 LIFF、LINE Webhook 與報表下載
// ==========================================
function doGet(e) {
  try {
    if (e && e.parameter && e.parameter.action === "downloadReport" && e.parameter.token) {
      const token = e.parameter.token.toString().trim();
      const raw = getAppCache().get("REPORT_DL_" + token);
      if (!raw) {
        return HtmlService.createHtmlOutput(
          "<div style='font-family:sans-serif;padding:24px;text-align:center;'>" +
          "<h3>⚠️ 報表下載連結已過期或無效</h3>" +
          "<p>連結有效期限為 15 分鐘，請回到 LINE 官方帳號重新點擊「📈 產生簽到報表」。</p></div>"
        );
      }
      const meta = JSON.parse(raw);
      const csvContent = buildMeetingReportCsv(meta.meetingName);
      if (!csvContent) {
        return ContentService.createTextOutput("找不到指定的會議資料").setMimeType(ContentService.MimeType.TEXT);
      }
      const safeFileName = meta.meetingName.replace(/[\\/:*?"<>|]/g, "_") + "_歷次簽到報表.csv";
      return ContentService.createTextOutput("\uFEFF" + csvContent)
        .setMimeType(ContentService.MimeType.CSV)
        .downloadAsFile(safeFileName);
    }
    return ContentService.createTextOutput("QRcode 簽到系統 API 運作正常").setMimeType(ContentService.MimeType.TEXT);
  } catch (err) {
    return ContentService.createTextOutput("下載異常: " + err.toString()).setMimeType(ContentService.MimeType.TEXT);
  }
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);

    // 1. 判斷是否為 LINE Bot 傳入的訊息事件 (Webhook)
    if (req.events && Array.isArray(req.events)) {
      handleLineWebhook(req.events);
      return ContentService.createTextOutput("OK").setMimeType(ContentService.MimeType.TEXT);
    }

    // 2. 來自 GitHub Pages / LIFF 前端的 API 請求
    const action = req.action;
    let result;

    switch (action) {
      case "getInitialData":
        result = getInitialData(req.myLineUserId);
        break;
      case "bindUser":
        result = bindUser(req.myLineUserId, req.name, req.idCode);
        break;
      case "processQrCheckIn":
        result = processQrCheckIn(req.myLineUserId, req.scannedCode, req.lat, req.lng);
        break;
      case "processGpsAutoCheckIn":
        result = processGpsAutoCheckIn(req.myLineUserId, req.lat, req.lng, req.accuracy);
        break;
      case "getAdminDashboardData":
        result = getAdminDashboardData(req.targetMeetingName, req.myLineUserId);
        break;
      case "adminManualCheckIn":
        result = adminManualCheckIn(req.name, req.myLineUserId, req.targetMeetingName);
        break;
      case "sendReminders":
        result = sendReminders(req.targetIds, req.meetingName);
        break;
      case "getMeetingSettingsData":
        result = getMeetingSettingsData(req.myLineUserId);
        break;
      case "saveMeetingSetting":
        result = saveMeetingSetting(req.myLineUserId, req.meetingData);
        break;
      case "toggleMeetingStatus":
        result = toggleMeetingStatus(req.myLineUserId, req.rowIndex, req.newStatus);
        break;
      default:
        result = { success: false, message: "無效的操作指令" };
    }

    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    return ContentService.createTextOutput(JSON.stringify({
      success: false,
      message: "後端執行異常: " + error.toString()
    })).setMimeType(ContentService.MimeType.JSON);
  }
}

// ==========================================
// 1. 初始化身分與會議驗證 (getInitialData)
// ==========================================
function getInitialData(myLineUserId) {
  let isBound = false;
  let userName = "";
  let userGroup = "";
  let userTitle = "";

  if (myLineUserId) {
    const teachers = getCachedTeachers();
    const cleanMyId = myLineUserId.toString().trim();

    for (let i = 0; i < teachers.length; i++) {
      if (teachers[i].lineUserId && teachers[i].lineUserId === cleanMyId) {
        isBound = true;
        userName = teachers[i].name;
        userGroup = teachers[i].group;
        
        const rawTitle = teachers[i].group;
        if (rawTitle) {
          userTitle = rawTitle.split(/[,/、\s]+/)[0];
        }
        break;
      }
    }
  }

  if (!isBound) {
    return {
      isBound: false,
      adminContact: getSystemSetting("ADMIN_CONTACT_NAME"),
      adminPhone: getSystemSetting("ADMIN_CONTACT_PHONE")
    };
  }

  // 判斷權限：最高系統管理員 OR 任一啟用會議之專屬管理員
  const isSysAdmin = isSystemAdmin(myLineUserId);
  const manageableMeetings = getManageableMeetingsForUser(userName, myLineUserId);
  const isAdmin = isSysAdmin || manageableMeetings.length > 0;

  // 1. 取得該教師當前時間段內「所有」符合的會議 (使用快取)
  const activeMeetings = getActiveMeetingsForUser(userName, userGroup);

  // 2. 查詢該教師今日「已簽到」的會議項目與時間明細 (共用倒序檢索)
  const signedMap = getTodaySignedMapForUser(myLineUserId);

  // 3. 為每場會議標記是否已簽到 (isSigned)、會議資訊與實際簽到時間
  const meetingsWithStatus = activeMeetings.map(m => {
    const signedInfo = signedMap.get(m.name);
    return {
      name: m.name,
      dateRule: m.dateRule || "",
      startTime: m.startTime || "",
      endTime: m.endTime || "",
      passcode: m.passcode,
      target: m.target,
      checkInMode: m.checkInMode || "純QR",
      hasGps: (m.lat !== null && m.lng !== null),
      radius: m.radius || 100,
      isSigned: Boolean(signedInfo),
      signedTime: signedInfo ? signedInfo.time : "",
      signedMethod: signedInfo ? signedInfo.method : "",
      signedDist: signedInfo ? signedInfo.dist : ""
    };
  });

  return {
    isBound: true,
    userName: userName,
    userTitle: userTitle,
    isAdmin: isAdmin,
    isSysAdmin: isSysAdmin,
    activeMeetings: meetingsWithStatus,
    activeMeeting: meetingsWithStatus.length > 0 ? meetingsWithStatus[0] : null
  };
}

// ==========================================
// 2. 身分綁定 (bindUser) - 3 位數識別碼
// ==========================================
function bindUser(myLineUserId, name, idCode) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const teacherSheet = ss.getSheetByName("教師主名單");
  if (!teacherSheet) return { success: false, message: "找不到「教師主名單」試算表！" };

  const cleanInputIdCode = idCode.trim().padStart(3, '0');
  const cleanInputName = name.trim();

  const data = teacherSheet.getDataRange().getValues();
  let targetRowIndex = -1;

  for (let i = 1; i < data.length; i++) {
    const rowName = data[i][0] ? data[i][0].toString().trim() : "";
    let rowIdCode = data[i][1] !== undefined && data[i][1] !== null ? data[i][1].toString().trim() : "";
    const rowLineId = data[i][2] ? data[i][2].toString().trim() : "";

    if (rowIdCode.length > 0 && rowIdCode.length < 3) {
      rowIdCode = rowIdCode.padStart(3, '0');
    }

    if (rowName === cleanInputName && rowIdCode === cleanInputIdCode) {
      if (rowLineId !== "") {
        if (rowLineId === myLineUserId) {
          return { success: false, message: "您已完成綁定，無需重複操作。" };
        } else {
          return { success: false, message: "⚠️ 此身分已被其他 LINE 帳號綁定，若有疑慮請聯絡管理員。" };
        }
      }
      targetRowIndex = i + 1;
      break;
    }
  }

  if (targetRowIndex === -1) {
    return { success: false, message: "⚠️ 查無此人或身分識別碼錯誤！請確認輸入是否正確。" };
  }

  const nowStr = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy/MM/dd HH:mm:ss");
  teacherSheet.getRange(targetRowIndex, 3).setValue(myLineUserId);
  teacherSheet.getRange(targetRowIndex, 4).setValue("已綁定");
  teacherSheet.getRange(targetRowIndex, 5).setValue(nowStr);

  clearTeacherCache(); // 清除快取，使新綁定即時生效

  return { success: true, message: "🎉 身分綁定成功！" };
}

// ==========================================
// 3. QR Code 比對與 GPS 自動簽到 (含地理圍欄)
// ==========================================

/**
 * 使用 Haversine 公式計算兩組經緯度間之公尺距離
 */
function calculateDistanceMeters(lat1, lng1, lat2, lng2) {
  const R = 6371000; // 地球平均半徑 (公尺)
  const toRad = deg => deg * Math.PI / 180;
  const dLat = toRad(lat2 - lat1);
  const dLng = toRad(lng2 - lng1);
  const a = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
            Math.cos(toRad(lat1)) * Math.cos(toRad(lat2)) *
            Math.sin(dLng / 2) * Math.sin(dLng / 2);
  const c = 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
  return R * c;
}

/**
 * 倒序查詢某位使用者今日已簽到的會議明細 Map (meetingName -> { time, method, dist })
 */
function getTodaySignedMapForUser(myLineUserId) {
  const signedMap = new Map();
  if (!myLineUserId) return signedMap;
  const cleanId = myLineUserId.toString().trim();
  const todayStr = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy/MM/dd");
  const recordSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("簽到紀錄");
  if (!recordSheet) return signedMap;

  const lastRow = recordSheet.getLastRow();
  if (lastRow > 1) {
    const records = recordSheet.getRange(2, 1, lastRow - 1, 9).getValues();
    for (let i = records.length - 1; i >= 0; i--) {
      if (!records[i][0]) continue;
      const rDate = new Date(records[i][0]);
      const rTime = Utilities.formatDate(rDate, "Asia/Taipei", "yyyy/MM/dd");
      if (rTime !== todayStr && (records.length - i) > 150) break;

      const rMeeting = records[i][1] ? records[i][1].toString().trim() : "";
      const rLineId = records[i][3] ? records[i][3].toString().trim() : "";
      const rStatus = records[i][4] ? records[i][4].toString().trim() : "";

      if (rTime === todayStr && rLineId === cleanId && (rStatus === "成功" || rStatus === "管理員代簽")) {
        if (!signedMap.has(rMeeting)) {
          signedMap.set(rMeeting, {
            time: Utilities.formatDate(rDate, "Asia/Taipei", "yyyy/MM/dd HH:mm:ss"),
            dist: records[i][6] ? records[i][6].toString().trim() : "-",
            method: records[i][8] ? records[i][8].toString().trim() : (rStatus === "管理員代簽" ? "管理員代簽" : "簽到")
          });
        }
      }
    }
  }
  return signedMap;
}

function processQrCheckIn(myLineUserId, scannedCode, lat, lng) {
  const teacherInfo = getTeacherInfoByLineId(myLineUserId);
  if (!teacherInfo || !teacherInfo.name) {
    return { success: false, message: "請先完成身分綁定！" };
  }

  const teacherName = teacherInfo.name;
  const teacherGroup = teacherInfo.group;

  const activeMeetings = getActiveMeetingsForUser(teacherName, teacherGroup);
  if (!activeMeetings || activeMeetings.length === 0) {
    return { success: false, message: "您目前無需要參加的開會場次，或已超過簽到時間。" };
  }

  const targetMeeting = activeMeetings.find(m => m.passcode && m.passcode.trim() === scannedCode.trim());
  if (!targetMeeting) {
    return { success: false, message: "⚠️ 簽到失敗：條碼不符！您掃描的不是您當前需參加會議的官方 QR Code。" };
  }

  const signedMap = getTodaySignedMapForUser(myLineUserId);
  if (signedMap.has(targetMeeting.name)) {
    const existing = signedMap.get(targetMeeting.name);
    return {
      success: false,
      message: `您已於 ${existing.time} 完成【${targetMeeting.name}】簽到（${existing.method}），請勿重複簽到！`
    };
  }

  if (targetMeeting.checkInMode === "GPS自動") {
    return {
      success: false,
      message: `⚠️ 【${targetMeeting.name}】為純「GPS自動」簽到場次，請點擊【立即使用 GPS 自動簽到】或於 LINE 傳送位置簽到！`
    };
  }

  let distNote = "-";
  let coordNote = "-";
  let methodNote = targetMeeting.checkInMode === "GPS+QR備援" ? "掃描簽到(QR備援)" : "掃描簽到";
  let verifyMsg = targetMeeting.checkInMode === "GPS+QR備援" ? "QR碼備援驗證通過" : "QR碼驗證通過";

  // 若該場會議啟用「QR+GPS雙重」驗證
  if (targetMeeting.checkInMode === "QR+GPS雙重") {
    if (targetMeeting.lat === null || targetMeeting.lng === null) {
      return { success: false, message: `⚠️ 【${targetMeeting.name}】已設為雙重驗證，但管理員尚未設定會場 GPS 座標，請聯絡管理員！` };
    }
    const numLat = Number(lat);
    const numLng = Number(lng);
    if (lat === undefined || lat === null || lng === undefined || lng === null || isNaN(numLat) || isNaN(numLng)) {
      return { success: false, needGps: true, message: `⚠️ 【${targetMeeting.name}】需要「QR + GPS 雙重驗證」，請允許手機位置權限後再試！` };
    }
    const dist = Math.round(calculateDistanceMeters(numLat, numLng, targetMeeting.lat, targetMeeting.lng));
    if (dist > targetMeeting.radius) {
      return {
        success: false,
        message: `⚠️ 雙重驗證失敗：您目前距離會場約 ${dist} 公尺（超出允許半徑 ${targetMeeting.radius} 公尺），請於會場範圍內簽到！`
      };
    }
    distNote = `距離 ${dist}m`;
    coordNote = `${numLat.toFixed(6)},${numLng.toFixed(6)}`;
    methodNote = "掃描簽到(含GPS)";
    verifyMsg = "QR+GPS雙重驗證通過";
  } else if (lat !== undefined && lat !== null && lng !== undefined && lng !== null && !isNaN(Number(lat)) && !isNaN(Number(lng))) {
    const numLat = Number(lat);
    const numLng = Number(lng);
    coordNote = `${numLat.toFixed(6)},${numLng.toFixed(6)}`;
    if (targetMeeting.lat !== null && targetMeeting.lng !== null) {
      const dist = Math.round(calculateDistanceMeters(numLat, numLng, targetMeeting.lat, targetMeeting.lng));
      distNote = `距離 ${dist}m`;
    }
  }

  const recordSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("簽到紀錄");
  const nowStr = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy/MM/dd HH:mm:ss");
  if (recordSheet) {
    recordSheet.appendRow([
      nowStr, targetMeeting.name, teacherName, myLineUserId,
      "成功", verifyMsg, distNote, coordNote, methodNote
    ]);
  }

  const meetingTimeInfo = (targetMeeting.dateRule || targetMeeting.startTime)
    ? `\n📅 會議時段：${targetMeeting.dateRule} ${targetMeeting.startTime}-${targetMeeting.endTime}（對象：${targetMeeting.target || "全體"}）`
    : "";
  const distSuffix = (distNote && distNote !== "-") ? `（${distNote}）` : "";
  return {
    success: true,
    message: `🎉 【${targetMeeting.name}】簽到成功！${meetingTimeInfo}\n🕒 簽到時間：${nowStr}\n📌 簽到方式：${methodNote}${distSuffix}`
  };
}

/**
 * GPS 地理圍欄自動簽到（供 LIFF 開頁自動觸發或手動點擊 GPS 簽到）
 */
function processGpsAutoCheckIn(myLineUserId, lat, lng, accuracy) {
  const teacherInfo = getTeacherInfoByLineId(myLineUserId);
  if (!teacherInfo || !teacherInfo.name) {
    return { success: false, message: "請先完成身分綁定！" };
  }

  const numLat = Number(lat);
  const numLng = Number(lng);
  if (lat === undefined || lat === null || lng === undefined || lng === null || isNaN(numLat) || isNaN(numLng)) {
    return { success: false, message: "無法取得有效的 GPS 座標。" };
  }

  const activeMeetings = getActiveMeetingsForUser(teacherInfo.name, teacherInfo.group);
  const signedMap = getTodaySignedMapForUser(myLineUserId);
  const gpsCandidates = activeMeetings.filter(m =>
    !signedMap.has(m.name) && (m.checkInMode === "GPS自動" || m.checkInMode === "GPS+QR備援") && m.lat !== null && m.lng !== null
  );

  if (gpsCandidates.length === 0) {
    return { success: false, checkedIn: [], outOfRange: [], message: "目前無待自動簽到的 GPS 會議。" };
  }

  const recordSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("簽到紀錄");
  const nowStr = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy/MM/dd HH:mm:ss");
  const checkedIn = [];
  const outOfRange = [];

  gpsCandidates.forEach(m => {
    const dist = Math.round(calculateDistanceMeters(numLat, numLng, m.lat, m.lng));
    if (dist <= m.radius) {
      if (recordSheet) {
        recordSheet.appendRow([
          nowStr, m.name, teacherInfo.name, myLineUserId,
          "成功", "GPS定位驗證通過", `距離 ${dist}m`, `${numLat.toFixed(6)},${numLng.toFixed(6)}`, "GPS自動簽到"
        ]);
      }
      checkedIn.push({
        name: m.name,
        dateRule: m.dateRule || "",
        startTime: m.startTime || "",
        endTime: m.endTime || "",
        target: m.target || "全體",
        distance: dist,
        mode: m.checkInMode
      });
    } else {
      outOfRange.push({ name: m.name, distance: dist, radius: m.radius, mode: m.checkInMode });
    }
  });

  if (checkedIn.length > 0) {
    const details = checkedIn.map(c =>
      `• 【${c.name}】（${c.dateRule} ${c.startTime}-${c.endTime}｜距離 ${c.distance}m）`
    ).join("\n");
    return {
      success: true,
      checkedIn: checkedIn,
      outOfRange: outOfRange,
      message: `🎉 GPS 自動簽到成功！\n${details}\n🕒 簽到時間：${nowStr}`
    };
  }

  const nearest = outOfRange[0];
  const accMsg = (accuracy && !isNaN(Number(accuracy))) ? `（手機定位誤差 ±${Math.round(Number(accuracy))}m）` : "";
  const hint = nearest.mode === "GPS+QR備援" ? "請靠近會場或改用下方 QR Code / 驗證碼備援簽到。" : "請靠近會場後點擊重試（本場僅限 GPS 簽到）。";
  return {
    success: false,
    checkedIn: [],
    outOfRange: outOfRange,
    message: `您目前距離【${nearest.name}】約 ${nearest.distance} 公尺（允許範圍 ${nearest.radius} 公尺內）${accMsg}，${hint}`
  };
}

// ==========================================
// 4. 管理員看板與相關邏輯 (支援分權管理)
// ==========================================
function getAdminDashboardData(targetMeetingName, myLineUserId) {
  // 1. 取得請求者姓名
  const teacherInfo = getTeacherInfoByLineId(myLineUserId);
  const userName = teacherInfo ? teacherInfo.name : "";

  // 2. 取得該使用者「有權限管理」的所有會議清單
  const manageableMeetings = getManageableMeetingsForUser(userName, myLineUserId);
  if (manageableMeetings.length === 0) {
    return { success: false, message: "⚠️ 您無權限開啟管理員看板或當前無可管理的會議。" };
  }

  // 3. 確定當前選擇的會議
  let meetingInfo = null;
  if (targetMeetingName) {
    meetingInfo = manageableMeetings.find(m => m.name === targetMeetingName);
  }
  if (!meetingInfo) {
    meetingInfo = manageableMeetings[0];
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const recordSheet = ss.getSheetByName("簽到紀錄");
  const todayStr = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy/MM/dd");
  const checkedSet = new Set();
  if (recordSheet) {
    const records = recordSheet.getDataRange().getValues();
    for (let i = 1; i < records.length; i++) {
      if (!records[i][0]) continue;
      const rTime = Utilities.formatDate(new Date(records[i][0]), "Asia/Taipei", "yyyy/MM/dd");
      if (rTime === todayStr && records[i][1] === meetingInfo.name && (records[i][4] === "成功" || records[i][4] === "管理員代簽")) {
        checkedSet.add(records[i][2].toString().trim());
      }
    }
  }

  const uncheckedList = [];
  let totalCount = 0;
  const teachers = getCachedTeachers();
  for (let i = 0; i < teachers.length; i++) {
    const tName = teachers[i].name;
    if (!tName) continue;
    const tGroup = teachers[i].group;

    if (isTeacherMatchMeetingTarget(tName, tGroup, meetingInfo.target)) {
      totalCount++;
      if (!checkedSet.has(tName)) {
        uncheckedList.push({
          name: tName,
          lineUserId: teachers[i].lineUserId,
          isBound: teachers[i].status === "已綁定"
        });
      }
    }
  }

  return {
    success: true,
    data: {
      meetingName: meetingInfo.name,
      totalCount: totalCount,
      checkedCount: checkedSet.size,
      uncheckedList: uncheckedList,
      allMeetings: manageableMeetings.map(m => m.name) // 僅傳回該使用者可管理的會議選單
    }
  };
}

function adminManualCheckIn(name, myLineUserId, targetMeetingName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const recordSheet = ss.getSheetByName("簽到紀錄");
  
  const teacherInfo = getTeacherInfoByLineId(myLineUserId);
  const adminName = teacherInfo ? teacherInfo.name : "管理員";

  const meetingInfo = getMeetingByName(targetMeetingName) || getLatestEnabledMeeting();

  const nowStr = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy/MM/dd HH:mm:ss");
  recordSheet.appendRow([nowStr, meetingInfo.name, name, "-", "管理員代簽", "-", "-", "-", `代簽 (${adminName})`]);
  return { success: true, message: `已成功為 ${name} 老師手動代簽【${meetingInfo.name}】！` };
}

function sendReminders(targetIds, meetingName) {
  const token = getSystemSetting("LINE_CHANNEL_ACCESS_TOKEN");
  if (!token) return { success: false, message: "未設定 LINE_CHANNEL_ACCESS_TOKEN！" };
  const validIds = targetIds.filter(id => id && id.trim() !== "");
  if (validIds.length === 0) return { success: false, message: "未簽到同仁皆尚未綁定 LINE 帳號。" };

  let successCount = 0;
  validIds.forEach(id => {
    const payload = {
      to: id,
      messages: [{
        type: "text",
        text: `🔔 【會議簽到提醒】\n您好：「${meetingName}」目前開放簽到中，請點開選單並【掃描現場 QR Code】完成簽到。`
      }]
    };
    try {
      const res = UrlFetchApp.fetch("https://api.line.me/v2/bot/message/push", {
        method: "post",
        headers: { "Content-Type": "application/json", "Authorization": "Bearer " + token },
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      });
      if (res.getResponseCode() === 200) successCount++;
    } catch (e) {}
  });
  return { success: true, message: `已成功發送提醒給 ${successCount} 位同仁！` };
}

// ==========================================
// 5. 權限檢查與輔助函式
// ==========================================
// 判斷是否為「最高系統管理員」 (使用快取)
function isSystemAdmin(myLineUserId) {
  if (!myLineUserId) return false;
  const adminIds = getCachedSystemAdmins();
  return adminIds.includes(myLineUserId.toString().trim());
}

// 取得使用者可存取/管理的所有會議 (使用快取)
function getManageableMeetingsForUser(userName, myLineUserId, includeDisabled) {
  const allMeetings = getCachedMeetings();
  const sysAdmin = isSystemAdmin(myLineUserId);
  const manageableList = [];

  for (let i = 0; i < allMeetings.length; i++) {
    const m = allMeetings[i];
    if (!m.name) continue;
    if (!includeDisabled && m.status !== "啟用") continue;

    // 權限檢查：若為最高系統管理員 OR 人名包含在 H 欄中
    if (sysAdmin || isNameInMeetingAdmins(userName, m.meetingAdmins)) {
      manageableList.push({
        name: m.name,
        passcode: m.passcode,
        target: m.target,
        status: m.status
      });
    }
  }
  return manageableList;
}

function isNameInMeetingAdmins(userName, meetingAdminsStr) {
  if (!userName || !meetingAdminsStr) return false;
  const adminNames = meetingAdminsStr.split(/[,，\s]+/).map(s => s.trim());
  return adminNames.includes(userName.trim());
}

function getTeacherInfoByLineId(myLineUserId) {
  if (!myLineUserId) return null;
  const teachers = getCachedTeachers();
  const cleanMyId = myLineUserId.toString().trim();
  for (let i = 0; i < teachers.length; i++) {
    if (teachers[i].lineUserId && teachers[i].lineUserId === cleanMyId) {
      return {
        name: teachers[i].name,
        group: teachers[i].group
      };
    }
  }
  return null;
}

function getActiveMeetingsForUser(teacherName, teacherGroup) {
  const allMeetings = getCachedMeetings();
  const now = new Date();
  const currentMinutes = now.getHours() * 60 + now.getMinutes();

  const activeMeetings = [];

  for (let i = 0; i < allMeetings.length; i++) {
    const m = allMeetings[i];
    if (m.status !== "啟用") continue;
    if (isMeetingOnDate(m.dateRule, now)) {
      const startMin = parseTimeToMinutes(m.startTime);
      const endMin = parseTimeToMinutes(m.endTime);
      if (startMin !== -1 && endMin !== -1 && currentMinutes >= startMin && currentMinutes <= endMin) {
        if (isTeacherMatchMeetingTarget(teacherName, teacherGroup, m.target)) {
          activeMeetings.push({
            name: m.name,
            dateRule: m.dateRule || "",
            startTime: m.startTime || "",
            endTime: m.endTime || "",
            passcode: m.passcode,
            target: m.target,
            checkInMode: m.checkInMode || "純QR",
            lat: m.lat,
            lng: m.lng,
            radius: m.radius || 100
          });
        }
      }
    }
  }
  return activeMeetings;
}

function getMeetingByName(name, includeDisabled) {
  if (!name) return null;
  const allMeetings = getCachedMeetings();
  for (let i = 0; i < allMeetings.length; i++) {
    const m = allMeetings[i];
    if (m.name === name.trim() && (includeDisabled || m.status === "啟用")) {
      return {
        name: m.name,
        passcode: m.passcode,
        target: m.target,
        status: m.status
      };
    }
  }
  return null;
}

function getLatestEnabledMeeting() {
  const allMeetings = getCachedMeetings();
  for (let i = allMeetings.length - 1; i >= 0; i--) {
    const m = allMeetings[i];
    if (m.status === "啟用") {
      return {
        name: m.name,
        passcode: m.passcode,
        target: m.target
      };
    }
  }
  return null;
}

function getAllEnabledMeetingNames() {
  const allMeetings = getCachedMeetings();
  const list = [];
  for (let i = 0; i < allMeetings.length; i++) {
    const m = allMeetings[i];
    if (m.status === "啟用" && m.name) list.push(m.name);
  }
  return list;
}

function isTeacherMatchMeetingTarget(teacherName, teacherGroupsStr, meetingTargetStr) {
  if (!meetingTargetStr || meetingTargetStr === "全體" || meetingTargetStr === "全體教師") return true;
  const targets = meetingTargetStr.split(/[,，\s]+/).map(s => s.trim());
  const teacherGroups = teacherGroupsStr.split(/[,，\s]+/).map(s => s.trim());
  if (targets.includes(teacherName)) return true;
  for (let group of teacherGroups) {
    if (group && targets.includes(group)) return true;
  }
  return false;
}

function isMeetingOnDate(dayRuleVal, targetDate) {
  if (!dayRuleVal) return false;
  const dayMap = ["週日", "週一", "週二", "週三", "週四", "週五", "週六"];
  const currentDayStr = dayMap[targetDate.getDay()];
  const dateStr1 = Utilities.formatDate(targetDate, "Asia/Taipei", "yyyy/MM/dd");
  let ruleStr = dayRuleVal instanceof Date ? Utilities.formatDate(dayRuleVal, "Asia/Taipei", "yyyy/MM/dd") : dayRuleVal.toString().trim();
  return ruleStr.includes(currentDayStr) || ruleStr.includes(dateStr1);
}

function parseTimeToMinutes(timeVal) {
  if (timeVal instanceof Date) return timeVal.getHours() * 60 + timeVal.getMinutes();
  if (typeof timeVal === "string" && timeVal.includes(":")) {
    const parts = timeVal.split(":");
    return parseInt(parts[0], 10) * 60 + parseInt(parts[1], 10);
  }
  return -1;
}

// ==========================================
// 6. 系統參數與預熱功能
// ==========================================
function getSystemSetting(keyName) {
  if (!keyName) return "";
  const searchKey = keyName.trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
  const settings = getCachedSystemSettings();
  return settings[searchKey] || "";
}

function smartPing() {
  const allMeetings = getCachedMeetings();
  const now = new Date();
  const currentMinutes = now.getHours() * 60 + now.getMinutes();
  let isAnyMeetingActive = false;

  for (let i = 0; i < allMeetings.length; i++) {
    const m = allMeetings[i];
    if (m.status !== "啟用") continue;

    if (isMeetingOnDate(m.dateRule, now)) {
      const startMin = parseTimeToMinutes(m.startTime);
      const endMin = parseTimeToMinutes(m.endTime);
      if (startMin !== -1 && endMin !== -1 && currentMinutes >= (startMin - 10) && currentMinutes <= endMin) {
        isAnyMeetingActive = true;
        break;
      }
    }
  }

  if (isAnyMeetingActive) {
    getCachedTeachers(); // 預熱快取
    Logger.log("🔥 偵測到開放中之會議，已完成預熱：" + Utilities.formatDate(now, "Asia/Taipei", "yyyy/MM/dd HH:mm:ss"));
  }
}

// ==========================================
// 7. LINE Bot Webhook 與管理員文字選單 + GPS 位置簽到
// ==========================================
function handleLineWebhook(events) {
  events.forEach(event => {
    if (event.type !== "message" || !event.message) return;
    const userId = event.source.userId;
    const replyToken = event.replyToken;

    // 處理 LINE 位置訊息 (GPS 傳送位置直接簽到)
    if (event.message.type === "location") {
      processLineLocationCheckIn(
        userId,
        replyToken,
        event.message.latitude,
        event.message.longitude,
        event.message.address || ""
      );
      return;
    }

    if (event.message.type === "text") {
      const userText = event.message.text.trim();
      const lowerText = userText.toLowerCase();

      const teacherInfo = getTeacherInfoByLineId(userId);
      const userName = teacherInfo ? teacherInfo.name : "";
      const sysAdmin = isSystemAdmin(userId);
      const manageableMeetings = getManageableMeetingsForUser(userName, userId, true);
      const isAdmin = sysAdmin || manageableMeetings.length > 0;

      // 1. 若非管理員：提供一般同仁友善引導 (含一鍵傳送位置按鈕)
      if (!isAdmin) {
        handleGeneralUserMessage(userId, replyToken, userText, teacherInfo);
        return;
      }

      // 2. 管理員指令處理 (點擊或輸入文字)
      if (lowerText === "qrcode" || lowerText === "qr" || userText.includes("條碼") || userText.includes("qr碼")) {
        processAdminQrCodeRequest(userId, replyToken);
      } else if (/^報表[：:]/.test(userText)) {
        const targetName = userText.replace(/^報表[：:]/, "").trim();
        processAdminReportRequest(userId, replyToken, targetName);
      } else if (userText.includes("報表") || lowerText === "report") {
        sendAdminReportSelectionMenu(userId, replyToken, userName);
      } else if (userText.includes("概況") || userText.includes("狀況") || userText.includes("統計") || lowerText === "status") {
        processAdminStatusRequest(userId, replyToken);
      } else if (userText.includes("未到") || userText.includes("未簽") || userText.includes("缺席")) {
        processAdminUncheckedListRequest(userId, replyToken);
      } else if (userText.includes("快取") || lowerText.includes("cache") || userText.includes("重整")) {
        processAdminClearCacheRequest(userId, replyToken);
      } else {
        // 預設或輸入「選單、指令、管理、help」：傳送管理員點擊選單
        sendAdminMenu(userId, replyToken, userName);
      }
    }
  });
}

// 產生一般教師的 Quick Reply 快捷按鈕
function getGeneralUserQuickReplyItems(isBound) {
  const liffUrl = "https://liff.line.me/" + (getSystemSetting("LIFF_ID") || "2011810210-ESVfHIBL");
  if (!isBound) {
    return [
      {
        type: "action",
        action: {
          type: "uri",
          label: "🔗 首次身分綁定",
          uri: liffUrl
        }
      }
    ];
  }
  return [
    {
      type: "action",
      action: {
        type: "location",
        label: "📍 傳送位置簽到"
      }
    },
    {
      type: "action",
      action: {
        type: "uri",
        label: "📱 開啟簽到頁面",
        uri: liffUrl
      }
    }
  ];
}

// 產生管理員專屬的 Quick Reply 橫向快捷按鈕 (點擊直接送出指令)
function getAdminQuickReplyItems() {
  const liffUrl = "https://liff.line.me/" + (getSystemSetting("LIFF_ID") || "2011810210-ESVfHIBL");
  return [
    {
      type: "action",
      action: {
        type: "location",
        label: "📍 傳送位置簽到"
      }
    },
    {
      type: "action",
      action: {
        type: "message",
        label: "📷 索取條碼 (QR)",
        text: "QR"
      }
    },
    {
      type: "action",
      action: {
        type: "message",
        label: "📊 簽到概況",
        text: "簽到概況"
      }
    },
    {
      type: "action",
      action: {
        type: "message",
        label: "👥 未簽到名單",
        text: "未簽到名單"
      }
    },
    {
      type: "action",
      action: {
        type: "message",
        label: "📈 產生簽到報表",
        text: "報表"
      }
    },
    {
      type: "action",
      action: {
        type: "message",
        label: "🔄 清除快取",
        text: "清除快取"
      }
    },
    {
      type: "action",
      action: {
        type: "uri",
        label: "📱 開啟管理看板",
        uri: liffUrl
      }
    },
    {
      type: "action",
      action: {
        type: "message",
        label: "❓ 顯示選單",
        text: "選單"
      }
    }
  ];
}

// 傳送管理員文字指令選單
function sendAdminMenu(userId, replyToken, userName) {
  const teacherInfo = getTeacherInfoByLineId(userId);
  const name = userName || (teacherInfo ? teacherInfo.name : "管理員");
  const sysAdmin = isSystemAdmin(userId);
  const roleName = sysAdmin ? "最高系統管理員" : "會議管理員";

  const menuText = 
`👮‍♂️ 【管理員文字指令選單】
您好，${name} (${roleName})！

您可直接「點擊下方橫向快捷按鈕」秒速下令，或輸入指令文字：

📍 【傳送位置簽到】：直接傳送地圖定位完成 GPS 簽到
📷 【QR】：產生今日會議現場簽到條碼
📊 【簽到概況】：查看今日會議應到/實到統計
👥 【未簽到名單】：列出尚未完成簽到的同仁
📈 【報表】：選擇會議產生歷次出席報表與 CSV 下載
🔄 【清除快取】：手動清除試算表快取
📱 【開啟管理看板】：進入手機簽到與管理看板

👇 請點擊鍵盤上方快捷按鈕即可直接執行！`;

  replyLineMessage(replyToken, [{
    type: "text",
    text: menuText
  }], getAdminQuickReplyItems());
}

// 一般同仁訊息引導
function handleGeneralUserMessage(userId, replyToken, userText, teacherInfo) {
  if (teacherInfo && teacherInfo.name) {
    replyLineMessage(replyToken, [{
      type: "text",
      text: `👋 您好，${teacherInfo.name} 老師！\n您可以點擊下方「📍 傳送位置簽到」直接定位簽到，或點「📱 開啟簽到頁面」掃描 QR Code！`
    }], getGeneralUserQuickReplyItems(true));
  } else {
    replyLineMessage(replyToken, [{
      type: "text",
      text: `👋 您好！您尚未完成教師身分綁定。\n請點擊下方按鈕開啟頁面完成綁定：`
    }], getGeneralUserQuickReplyItems(false));
  }
}

// 處理 LINE 原生位置訊息簽到 (event.message.type === "location")
function processLineLocationCheckIn(userId, replyToken, lat, lng, address) {
  const teacherInfo = getTeacherInfoByLineId(userId);
  const sysAdmin = isSystemAdmin(userId);
  const userName = teacherInfo ? teacherInfo.name : "";
  const manageableMeetings = teacherInfo ? getManageableMeetingsForUser(userName, userId) : [];
  const isAdmin = sysAdmin || manageableMeetings.length > 0;

  if (!teacherInfo || !teacherInfo.name) {
    replyLineMessage(replyToken, [{
      type: "text",
      text: "⚠️ 您尚未完成教師身分綁定，無法進行位置簽到！請先點下方按鈕完成綁定。"
    }], getGeneralUserQuickReplyItems(false));
    return;
  }

  const quickReply = isAdmin ? getAdminQuickReplyItems() : getGeneralUserQuickReplyItems(true);
  const activeMeetings = getActiveMeetingsForUser(teacherInfo.name, teacherInfo.group);

  if (!activeMeetings || activeMeetings.length === 0) {
    replyLineMessage(replyToken, [{
      type: "text",
      text: `ℹ️ ${teacherInfo.name} 老師您好：您目前時段無需要簽到的開放中會議。`
    }], quickReply);
    return;
  }

  const signedMap = getTodaySignedMapForUser(userId);
  const unsigned = activeMeetings.filter(m => !signedMap.has(m.name));
  if (unsigned.length === 0) {
    const summaryLines = activeMeetings.map(m => {
      const info = signedMap.get(m.name);
      return `• 【${m.name}】(${m.dateRule} ${m.startTime}-${m.endTime})\n   🕒 ${info ? info.time : "今日已簽到"}（${info ? info.method : "已完成"}）`;
    }).join("\n");
    replyLineMessage(replyToken, [{
      type: "text",
      text: `✅ ${teacherInfo.name} 老師您好：您今日需參加的會議皆已完成簽到！\n\n${summaryLines}`
    }], quickReply);
    return;
  }

  const gpsAutoMeetings = unsigned.filter(m => (m.checkInMode === "GPS自動" || m.checkInMode === "GPS+QR備援") && m.lat !== null && m.lng !== null);
  const dualMeetings = unsigned.filter(m => m.checkInMode === "QR+GPS雙重");
  const qrOnlyMeetings = unsigned.filter(m => m.checkInMode === "純QR" || ((m.checkInMode === "GPS自動" || m.checkInMode === "GPS+QR備援") && (m.lat === null || m.lng === null)));

  const recordSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("簽到紀錄");
  const nowStr = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy/MM/dd HH:mm:ss");
  const numLat = Number(lat);
  const numLng = Number(lng);

  const successList = [];
  const outOfRangeList = [];

  gpsAutoMeetings.forEach(m => {
    const dist = Math.round(calculateDistanceMeters(numLat, numLng, m.lat, m.lng));
    if (dist <= m.radius) {
      if (recordSheet) {
        recordSheet.appendRow([
          nowStr, m.name, teacherInfo.name, userId,
          "成功", "LINE位置驗證通過", `距離 ${dist}m`, `${numLat.toFixed(6)},${numLng.toFixed(6)}`, "LINE位置簽到"
        ]);
      }
      successList.push(`✅ 【${m.name}】\n   📅 ${m.dateRule} ${m.startTime}-${m.endTime}｜距離會場 ${dist}m`);
    } else {
      outOfRangeList.push(`❌ 【${m.name}】：距離約 ${dist}m（需在 ${m.radius}m 內）`);
    }
  });

  const replyLines = [];
  if (successList.length > 0) {
    replyLines.push(`🎉 ${teacherInfo.name} 老師，位置簽到成功！\n🕒 簽到時間：${nowStr}\n${successList.join("\n")}`);
  }
  if (outOfRangeList.length > 0) {
    replyLines.push(`⚠️ 以下場次距離超出範圍：\n${outOfRangeList.join("\n")}`);
  }
  if (dualMeetings.length > 0) {
    const names = dualMeetings.map(m => `【${m.name}】`).join("、");
    replyLines.push(`🔒 ${names} 為「QR + GPS 雙重驗證」場次，請點擊下方【📱 開啟簽到頁面】掃描現場 QR Code 完成簽到。`);
  }
  if (qrOnlyMeetings.length > 0 && successList.length === 0 && outOfRangeList.length === 0) {
    const names = qrOnlyMeetings.map(m => `【${m.name}】`).join("、");
    replyLines.push(`📷 ${names} 未開啟純 GPS 簽到，請點擊下方【📱 開啟簽到頁面】掃描現場 QR Code 或輸入驗證碼。`);
  }

  replyLineMessage(replyToken, [{
    type: "text",
    text: replyLines.join("\n\n")
  }], quickReply);
}

// 1. 產生今日簽到條碼
function processAdminQrCodeRequest(userId, replyToken) {
  const teacherInfo = getTeacherInfoByLineId(userId);
  const userName = teacherInfo ? teacherInfo.name : "";
  const sysAdmin = isSystemAdmin(userId);

  const todayMeetings = getTodayEnabledMeetings();
  const allowedMeetings = todayMeetings.filter(m => sysAdmin || isNameInMeetingAdmins(userName, m.meetingAdmin));

  if (allowedMeetings.length === 0) {
    replyLineMessage(replyToken, [{
      type: "text",
      text: "ℹ️ 您目前無管理權限，或今日無可管理的啟用中會議。"
    }], getAdminQuickReplyItems());
    return;
  }

  const messages = [];
  allowedMeetings.forEach(meeting => {
    if (!meeting.passcode) {
      messages.push({
        type: "text",
        text: `📌 【${meeting.name}】未設定現場驗證碼。`
      });
    } else {
      const qrImageUrl = `https://api.qrserver.com/v1/create-qr-code/?size=500x500&data=${encodeURIComponent(meeting.passcode)}`;
      messages.push({
        type: "text",
        text: `📷 【${meeting.name}】現場簽到 QR Code\n驗證碼：${meeting.passcode}`
      });
      messages.push({
        type: "image",
        originalContentUrl: qrImageUrl,
        previewImageUrl: qrImageUrl
      });
    }
  });

  replyLineMessage(replyToken, messages.slice(0, 5), getAdminQuickReplyItems());
}

// 2. 查詢今日簽到概況
function processAdminStatusRequest(userId, replyToken) {
  const teacherInfo = getTeacherInfoByLineId(userId);
  const userName = teacherInfo ? teacherInfo.name : "";
  const sysAdmin = isSystemAdmin(userId);

  const todayMeetings = getTodayEnabledMeetings();
  const allowedMeetings = todayMeetings.filter(m => sysAdmin || isNameInMeetingAdmins(userName, m.meetingAdmin));

  if (allowedMeetings.length === 0) {
    replyLineMessage(replyToken, [{
      type: "text",
      text: "ℹ️ 今日查無您可管理的啟用中會議。"
    }], getAdminQuickReplyItems());
    return;
  }

  const todayStr = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy/MM/dd");
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const recordSheet = ss.getSheetByName("簽到紀錄");

  const checkedMap = new Map();
  if (recordSheet) {
    const lastRow = recordSheet.getLastRow();
    if (lastRow > 1) {
      const records = recordSheet.getRange(2, 1, lastRow - 1, 5).getValues();
      for (let i = records.length - 1; i >= 0; i--) {
        if (!records[i][0]) continue;
        const rTime = Utilities.formatDate(new Date(records[i][0]), "Asia/Taipei", "yyyy/MM/dd");
        if (rTime !== todayStr && (records.length - i) > 150) break;

        const rMeeting = records[i][1] ? records[i][1].toString().trim() : "";
        const rName = records[i][2] ? records[i][2].toString().trim() : "";
        const rStatus = records[i][4] ? records[i][4].toString().trim() : "";

        if (rTime === todayStr && (rStatus === "成功" || rStatus === "管理員代簽")) {
          if (!checkedMap.has(rMeeting)) checkedMap.set(rMeeting, new Set());
          checkedMap.get(rMeeting).add(rName);
        }
      }
    }
  }

  const teachers = getCachedTeachers();
  let text = `📊 【今日會議簽到概況】\n📅 日期：${todayStr}\n`;

  allowedMeetings.forEach((m, idx) => {
    let totalCount = 0;
    for (let i = 0; i < teachers.length; i++) {
      if (teachers[i].name && isTeacherMatchMeetingTarget(teachers[i].name, teachers[i].group, m.target || "全體")) {
        totalCount++;
      }
    }

    const checkedSet = checkedMap.get(m.name) || new Set();
    const checkedCount = checkedSet.size;
    const uncheckedCount = Math.max(0, totalCount - checkedCount);
    const rate = totalCount > 0 ? ((checkedCount / totalCount) * 100).toFixed(1) + "%" : "0%";

    text += `\n${idx + 1}. 📍 【${m.name}】`;
    text += `\n   👥 應到：${totalCount} 人 | ✅ 實到：${checkedCount} 人`;
    text += `\n   ⏳ 未到：${uncheckedCount} 人 | 📈 出席率：${rate}`;
  });

  text += `\n\n👉 點擊下方【👥 未簽到名單】可查看缺席名冊。`;

  replyLineMessage(replyToken, [{
    type: "text",
    text: text
  }], getAdminQuickReplyItems());
}

// 3. 查詢今日未簽到人員名單
function processAdminUncheckedListRequest(userId, replyToken) {
  const teacherInfo = getTeacherInfoByLineId(userId);
  const userName = teacherInfo ? teacherInfo.name : "";
  const sysAdmin = isSystemAdmin(userId);

  const todayMeetings = getTodayEnabledMeetings();
  const allowedMeetings = todayMeetings.filter(m => sysAdmin || isNameInMeetingAdmins(userName, m.meetingAdmin));

  if (allowedMeetings.length === 0) {
    replyLineMessage(replyToken, [{
      type: "text",
      text: "ℹ️ 今日查無您可管理的啟用中會議。"
    }], getAdminQuickReplyItems());
    return;
  }

  const todayStr = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy/MM/dd");
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const recordSheet = ss.getSheetByName("簽到紀錄");

  const checkedMap = new Map();
  if (recordSheet) {
    const lastRow = recordSheet.getLastRow();
    if (lastRow > 1) {
      const records = recordSheet.getRange(2, 1, lastRow - 1, 5).getValues();
      for (let i = records.length - 1; i >= 0; i--) {
        if (!records[i][0]) continue;
        const rTime = Utilities.formatDate(new Date(records[i][0]), "Asia/Taipei", "yyyy/MM/dd");
        if (rTime !== todayStr && (records.length - i) > 150) break;

        const rMeeting = records[i][1] ? records[i][1].toString().trim() : "";
        const rName = records[i][2] ? records[i][2].toString().trim() : "";
        const rStatus = records[i][4] ? records[i][4].toString().trim() : "";

        if (rTime === todayStr && (rStatus === "成功" || rStatus === "管理員代簽")) {
          if (!checkedMap.has(rMeeting)) checkedMap.set(rMeeting, new Set());
          checkedMap.get(rMeeting).add(rName);
        }
      }
    }
  }

  const teachers = getCachedTeachers();
  let text = `👥 【今日未簽到名單】\n📅 日期：${todayStr}\n`;

  allowedMeetings.forEach(m => {
    const checkedSet = checkedMap.get(m.name) || new Set();
    const uncheckeds = [];

    for (let i = 0; i < teachers.length; i++) {
      const tName = teachers[i].name;
      if (tName && isTeacherMatchMeetingTarget(tName, teachers[i].group, m.target || "全體")) {
        if (!checkedSet.has(tName)) {
          const boundTag = teachers[i].status === "已綁定" ? "已綁定" : "未綁定";
          uncheckeds.push(`${tName} (${boundTag})`);
        }
      }
    }

    text += `\n📌 【${m.name}】(未到 ${uncheckeds.length} 人)`;
    if (uncheckeds.length === 0) {
      text += `\n   🎉 全員皆已完成簽到！`;
    } else {
      const displayList = uncheckeds.slice(0, 25);
      text += `\n   ` + displayList.join("、");
      if (uncheckeds.length > 25) {
        text += `\n   ...等共 ${uncheckeds.length} 人`;
      }
    }
  });

  text += `\n\n💡 提示：若需一鍵 LINE 催簽提醒或代簽，請點擊【📱 開啟管理看板】。`;

  replyLineMessage(replyToken, [{
    type: "text",
    text: text
  }], getAdminQuickReplyItems());
}

// 4. 清除系統快取
function processAdminClearCacheRequest(userId, replyToken) {
  clearAllSystemCaches();
  replyLineMessage(replyToken, [{
    type: "text",
    text: "🔄 【系統快取已清除完成】\n已成功重整所有試算表快取！下次連線將直接讀取試算表之最新資料。"
  }], getAdminQuickReplyItems());
}

// 5. LINE Bot：顯示可產生報表的會議選擇選單
function sendAdminReportSelectionMenu(userId, replyToken, userName) {
  const teacherInfo = getTeacherInfoByLineId(userId);
  const name = userName || (teacherInfo ? teacherInfo.name : "管理員");
  const manageableMeetings = getManageableMeetingsForUser(name, userId, true);

  if (!manageableMeetings || manageableMeetings.length === 0) {
    replyLineMessage(replyToken, [{
      type: "text",
      text: "ℹ️ 目前查無您可管理或可產生報表的會議。"
    }], getAdminQuickReplyItems());
    return;
  }

  const quickItems = manageableMeetings.slice(0, 12).map(m => ({
    type: "action",
    action: {
      type: "message",
      label: ("📈 " + m.name).substring(0, 20),
      text: "報表：" + m.name
    }
  }));
  quickItems.push({
    type: "action",
    action: {
      type: "message",
      label: "🔙 返回主選單",
      text: "選單"
    }
  });

  const listText = manageableMeetings.map((m, idx) =>
    `${idx + 1}. ${m.name} (${m.status || "啟用"})`
  ).join("\n");

  replyLineMessage(replyToken, [{
    type: "text",
    text: `📈 【產生歷次會議出席報表】\n請點擊下方按鈕選擇會議，系統將直接回傳歷次出席統計與 CSV 下載連結（無需開啟試算表）：\n\n${listText}`
  }], quickItems);
}

// 6. LINE Bot：執行報表產生並回傳摘要 + 15 分鐘 CSV 下載連結
function processAdminReportRequest(userId, replyToken, meetingName) {
  const teacherInfo = getTeacherInfoByLineId(userId);
  const userName = teacherInfo ? teacherInfo.name : "";
  const sysAdmin = isSystemAdmin(userId);
  const manageableMeetings = getManageableMeetingsForUser(userName, userId, true);
  const allowed = sysAdmin || manageableMeetings.some(m => m.name === meetingName);

  if (!allowed) {
    replyLineMessage(replyToken, [{
      type: "text",
      text: `⚠️ 您無權限查詢或產生【${meetingName}】的出席報表。`
    }], getAdminQuickReplyItems());
    return;
  }

  const reportData = buildMeetingReportData(meetingName);
  if (!reportData.success) {
    replyLineMessage(replyToken, [{
      type: "text",
      text: `⚠️ ${reportData.message}`
    }], getAdminQuickReplyItems());
    return;
  }

  // 同時在試算表更新「報表_會議名稱」工作表
  const sheetRes = generateAttendanceReport(meetingName);

  // 建立 15 分鐘有效的安全 CSV 下載連結
  let downloadUrl = "";
  try {
    const webAppUrl = ScriptApp.getService().getUrl();
    if (webAppUrl) {
      const token = Utilities.getUuid().replace(/-/g, "");
      getAppCache().put("REPORT_DL_" + token, JSON.stringify({ meetingName: meetingName }), 900);
      downloadUrl = `${webAppUrl}?action=downloadReport&token=${token}`;
    }
  } catch (e) {}

  let msgText = `📈 【${reportData.meetingName}】歷次簽到報表\n`;
  msgText += `📌 應到對象：${reportData.target}（每場應到 ${reportData.totalTarget} 人）\n`;
  msgText += `📅 累計開會：${reportData.sessionCount} 次\n`;

  if (reportData.sessionCount === 0) {
    msgText += `\n☕ 目前尚無任何簽到紀錄。`;
  } else {
    msgText += `📊 整體出席率：${reportData.overallRate}（${reportData.totalActualAttendances}/${reportData.totalExpectedAttendances} 人次）\n`;
    msgText += `\n【各次開會出席摘要（由新到舊）】`;

    const recentSessions = reportData.perDateSummary.slice().reverse().slice(0, 8);
    recentSessions.forEach(s => {
      const absentText = s.absentNames.length === 0
        ? "全員到齊"
        : (s.absentNames.length <= 8 ? `未到：${s.absentNames.join("、")}` : `未到 ${s.absentNames.length} 人`);
      msgText += `\n• ${s.dateKey}｜實到 ${s.attendedCount}/${s.totalTarget} (${s.rate})\n   ${absentText}`;
    });
    if (reportData.perDateSummary.length > 8) {
      msgText += `\n...另有 ${reportData.perDateSummary.length - 8} 場較早紀錄，請下載完整報表查看`;
    }
  }

  if (downloadUrl) {
    msgText += `\n\n📥 【免開試算表直接下載 CSV 報表（15 分鐘內有效）】\n${downloadUrl}`;
  }
  if (sheetRes && sheetRes.sheetUrl) {
    msgText += `\n\n📑 【試算表統計頁籤 (${sheetRes.sheetName})】\n${sheetRes.sheetUrl}`;
  }

  replyLineMessage(replyToken, [{
    type: "text",
    text: msgText
  }], getAdminQuickReplyItems());
}

function getTodayEnabledMeetings() {
  const allMeetings = getCachedMeetings();
  const now = new Date();
  const meetings = [];

  for (let i = 0; i < allMeetings.length; i++) {
    const m = allMeetings[i];
    if (m.status !== "啟用") continue;

    if (isMeetingOnDate(m.dateRule, now)) {
      meetings.push({
        name: m.name,
        passcode: m.passcode,
        target: m.target || "全體",
        meetingAdmin: m.meetingAdmins // 會議管理員
      });
    }
  }
  return meetings;
}

function replyLineMessage(replyToken, messages, quickReplyItems) {
  const token = getSystemSetting("LINE_CHANNEL_ACCESS_TOKEN");
  if (!token) return;

  if (quickReplyItems && quickReplyItems.length > 0 && messages.length > 0) {
    const lastMsg = messages[messages.length - 1];
    lastMsg.quickReply = {
      items: quickReplyItems
    };
  }

  const payload = { replyToken: replyToken, messages: messages };
  try {
    UrlFetchApp.fetch("https://api.line.me/v2/bot/message/reply", {
      method: "post",
      headers: { "Content-Type": "application/json", "Authorization": "Bearer " + token },
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
  } catch (e) {
    Logger.log("LINE 回覆失敗: " + e);
  }
}

// ==========================================
// 8. 試算表選單與擴充工具
// ==========================================
function onOpen() {
  SpreadsheetApp.getUi().createMenu('會議管理功能')
    .addItem('🏷️ 批次新增教師標籤', 'showTagModal')
    .addItem('📷 產生會議驗證碼 QR Code', 'showQRCodeModal')
    .addItem('📊 產生會議出席統計報表', 'showReportModal')
    .addSeparator()
    .addItem('🔄 清除系統快取 (重載設定)', 'clearAllSystemCaches')
    .addToUi();
}

function showTagModal() {
  const html = HtmlService.createTemplateFromFile('TagDialog').evaluate().setWidth(480).setHeight(620);
  SpreadsheetApp.getUi().showModalDialog(html, '批次設定教師職務/群組標籤');
}

function getTeacherListForTagging() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const teacherSheet = ss.getSheetByName("教師主名單");
  if (!teacherSheet) return [];
  const data = teacherSheet.getDataRange().getValues();
  const teachers = [];
  for (let i = 1; i < data.length; i++) {
    const name = data[i][0] ? data[i][0].toString().trim() : "";
    if (name) {
      teachers.push({
        rowIndex: i + 1,
        name: name,
        currentTag: data[i][5] ? data[i][5].toString().trim() : ""
      });
    }
  }
  return teachers;
}

function addTagsToTeachers(selectedRowIndexes, newTag) {
  try {
    if (!newTag || newTag.trim() === "") return { success: false, message: "標籤主題不可為空！" };
    if (!selectedRowIndexes || selectedRowIndexes.length === 0) return { success: false, message: "請至少勾選一位教師！" };

    const cleanTag = newTag.trim();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const teacherSheet = ss.getSheetByName("教師主名單");

    let updatedCount = 0;
    selectedRowIndexes.forEach(rowIndex => {
      const cell = teacherSheet.getRange(rowIndex, 6);
      const currentVal = cell.getValue() ? cell.getValue().toString().trim() : "";

      if (!currentVal) {
        cell.setValue(cleanTag);
        updatedCount++;
      } else {
        const tags = currentVal.split(/[,，]\s*/).map(t => t.trim());
        if (!tags.includes(cleanTag)) {
          tags.push(cleanTag);
          cell.setValue(tags.join(", "));
          updatedCount++;
        }
      }
    });

    clearTeacherCache(); // 清除快取

    return { success: true, message: `🎉 成功為 ${updatedCount} 位教師新增標籤【${cleanTag}】！` };
  } catch (e) {
    return { success: false, message: "寫入失敗: " + e.toString() };
  }
}

function showQRCodeModal() {
  const template = HtmlService.createTemplateFromFile('QRCodeDialog');
  template.meetings = getEnabledMeetingsForQRCode();
  const html = template.evaluate().setWidth(480).setHeight(500);
  SpreadsheetApp.getUi().showModalDialog(html, '📷 現場驗證碼 QR Code');
}

function showReportModal() {
  const template = HtmlService.createTemplateFromFile('ReportDialog');
  template.meetings = getAllMeetingNames();
  const html = template.evaluate().setWidth(420).setHeight(320);
  SpreadsheetApp.getUi().showModalDialog(html, '📊 產生會議出席統計報表');
}

function getEnabledMeetingsForQRCode() {
  const allMeetings = getCachedMeetings();
  const meetings = [];
  for (let i = 0; i < allMeetings.length; i++) {
    const m = allMeetings[i];
    if (m.name && m.status === "啟用") {
      meetings.push({
        name: m.name,
        passcode: m.passcode,
        target: m.target
      });
    }
  }
  return meetings;
}

function getAllMeetingNames() {
  const allMeetings = getCachedMeetings();
  const names = [];
  for (let i = 0; i < allMeetings.length; i++) {
    if (allMeetings[i].name) names.push(allMeetings[i].name);
  }
  return names;
}

/**
 * 彙整指定會議（包含所有同名稱之歷次開會紀錄）的完整統計資料
 */
function buildMeetingReportData(meetingName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const meetingInfo = getMeetingByName(meetingName, true) || getLatestEnabledMeeting();
  if (!meetingInfo) {
    return { success: false, message: "找不到指定的會議設定資料！" };
  }

  const targetName = meetingInfo.name;
  const recordSheet = ss.getSheetByName("簽到紀錄");

  const teachers = getCachedTeachers();
  const teacherGroupMap = new Map();
  const targetTeachers = [];
  for (let i = 0; i < teachers.length; i++) {
    const tName = teachers[i].name;
    if (!tName) continue;
    const tGroup = teachers[i].group || "";
    teacherGroupMap.set(tName, tGroup);
    if (isTeacherMatchMeetingTarget(tName, tGroup, meetingInfo.target)) {
      targetTeachers.push({ name: tName, group: tGroup });
    }
  }

  const dateSet = new Set();
  const matrixMap = new Map(); // teacherName -> Map(dateKey -> recordInfo)
  const detailRecords = [];

  if (recordSheet) {
    const lastRow = recordSheet.getLastRow();
    if (lastRow > 1) {
      const records = recordSheet.getRange(2, 1, lastRow - 1, 9).getValues();
      for (let i = 1 - 1; i < records.length; i++) {
        if (!records[i][0]) continue;
        const rMeeting = records[i][1] ? records[i][1].toString().trim() : "";
        const rStatus = records[i][4] ? records[i][4].toString().trim() : "";
        if (rMeeting !== targetName || (rStatus !== "成功" && rStatus !== "管理員代簽")) continue;

        const rDate = new Date(records[i][0]);
        const dateKey = Utilities.formatDate(rDate, "Asia/Taipei", "yyyy/MM/dd");
        const fullTime = Utilities.formatDate(rDate, "Asia/Taipei", "yyyy/MM/dd HH:mm:ss");
        const shortTime = Utilities.formatDate(rDate, "Asia/Taipei", "HH:mm");
        const rName = records[i][2] ? records[i][2].toString().trim() : "";
        const rDist = records[i][6] ? records[i][6].toString().trim() : "-";
        const rMethod = records[i][8] ? records[i][8].toString().trim() : (records[i][5] || "簽到");

        dateSet.add(dateKey);
        if (!matrixMap.has(rName)) matrixMap.set(rName, new Map());
        matrixMap.get(rName).set(dateKey, {
          fullTime: fullTime,
          shortTime: shortTime,
          method: rMethod,
          dist: rDist,
          status: rStatus
        });

        detailRecords.push({
          dateKey: dateKey,
          fullTime: fullTime,
          name: rName,
          group: teacherGroupMap.get(rName) || "-",
          status: rStatus === "管理員代簽" ? "已出席(代簽)" : "已出席",
          method: rMethod,
          dist: rDist
        });
      }
    }
  }

  // 依開會日期由舊到新排列矩陣欄位；明細依時間由新到舊排列
  const dates = Array.from(dateSet).sort();
  detailRecords.sort((a, b) => (b.fullTime > a.fullTime ? 1 : b.fullTime < a.fullTime ? -1 : 0));

  const sessionCount = dates.length;
  const totalTarget = targetTeachers.length;
  const perDateSummary = dates.map(dateKey => {
    let attendedCount = 0;
    const absentNames = [];
    targetTeachers.forEach(t => {
      const tDates = matrixMap.get(t.name);
      if (tDates && tDates.has(dateKey)) {
        attendedCount++;
      } else {
        absentNames.push(t.name);
      }
    });
    const rate = totalTarget > 0 ? ((attendedCount / totalTarget) * 100).toFixed(1) + "%" : "0%";
    return {
      dateKey: dateKey,
      attendedCount: attendedCount,
      totalTarget: totalTarget,
      rate: rate,
      absentNames: absentNames
    };
  });

  let totalActualAttendances = 0;
  const teacherMatrix = targetTeachers.map(t => {
    const tDates = matrixMap.get(t.name);
    let attendedSessions = 0;
    const cells = dates.map(dateKey => {
      const info = tDates ? tDates.get(dateKey) : null;
      if (info) {
        attendedSessions++;
        return `✅ ${info.shortTime} (${info.method})`;
      }
      return "❌ 未出席";
    });
    totalActualAttendances += attendedSessions;
    const personalRate = sessionCount > 0 ? ((attendedSessions / sessionCount) * 100).toFixed(1) + "%" : "0%";
    return {
      name: t.name,
      group: t.group || "-",
      attendedSessions: attendedSessions,
      totalSessions: sessionCount,
      personalRate: personalRate,
      cells: cells
    };
  });

  const totalExpectedAttendances = totalTarget * sessionCount;
  const overallRate = totalExpectedAttendances > 0
    ? ((totalActualAttendances / totalExpectedAttendances) * 100).toFixed(1) + "%"
    : "0%";

  return {
    success: true,
    meetingName: targetName,
    target: meetingInfo.target || "全體",
    dates: dates,
    sessionCount: sessionCount,
    totalTarget: totalTarget,
    totalExpectedAttendances: totalExpectedAttendances,
    totalActualAttendances: totalActualAttendances,
    overallRate: overallRate,
    perDateSummary: perDateSummary,
    teacherMatrix: teacherMatrix,
    detailRecords: detailRecords
  };
}

/**
 * 產生歷次會議出席報表之 CSV 字串（供 LINE Bot 下載連結使用）
 */
function buildMeetingReportCsv(meetingName) {
  const data = buildMeetingReportData(meetingName);
  if (!data.success) return "";

  const escapeCsv = val => {
    const str = (val === undefined || val === null) ? "" : val.toString();
    return `"${str.replace(/"/g, '""')}"`;
  };
  const lines = [];
  const nowStr = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy/MM/dd HH:mm");

  lines.push([`【${data.meetingName}】歷次會議出席統計報表`, `報表產生時間：${nowStr}`].map(escapeCsv).join(","));
  lines.push(["統計場次數", "每場應到人數", "總應到人次", "總實到人次", "整體出席率"].map(escapeCsv).join(","));
  lines.push([data.sessionCount, data.totalTarget, data.totalExpectedAttendances, data.totalActualAttendances, data.overallRate].map(escapeCsv).join(","));
  lines.push("");

  lines.push(["=== 教師歷次出席總表 ==="].map(escapeCsv).join(","));
  const matrixHeaders = ["教師姓名", "職務/標籤", "累計出席次數", "個人出席率"].concat(
    data.dates.length > 0 ? data.dates : ["目前狀態"]
  );
  lines.push(matrixHeaders.map(escapeCsv).join(","));

  data.teacherMatrix.forEach(t => {
    const row = [
      t.name,
      t.group,
      `${t.attendedSessions}/${t.totalSessions}`,
      t.personalRate
    ].concat(data.dates.length > 0 ? t.cells : ["尚無開會紀錄"]);
    lines.push(row.map(escapeCsv).join(","));
  });

  lines.push("");
  lines.push(["=== 所有同會議簽到明細紀錄 (由新到舊) ==="].map(escapeCsv).join(","));
  lines.push(["開會日期", "簽到時間", "教師姓名", "職務/標籤", "簽到狀態", "簽到方式", "誤差距離"].map(escapeCsv).join(","));
  data.detailRecords.forEach(r => {
    lines.push([r.dateKey, r.fullTime, r.name, r.group, r.status, r.method, r.dist].map(escapeCsv).join(","));
  });

  return lines.join("\r\n");
}

function generateAttendanceReport(meetingName) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const data = buildMeetingReportData(meetingName);
    if (!data.success) return { success: false, message: data.message };

    const cleanSheetName = `報表_${data.meetingName.substring(0, 15)}`;
    let reportSheet = ss.getSheetByName(cleanSheetName);
    if (reportSheet) {
      reportSheet.clear();
    } else {
      reportSheet = ss.insertSheet(cleanSheetName);
    }

    reportSheet.getRange("A1")
      .setValue(`📊 【${data.meetingName}】歷次會議出席統計報表 (共 ${data.sessionCount} 次)`)
      .setFontSize(14)
      .setFontWeight("bold");

    reportSheet.getRange("A2:F2")
      .setValues([["統計場次數", "每場應到人數", "總應到人次", "總實到人次", "整體出席率", "報表建立時間"]])
      .setFontWeight("bold")
      .setBackground("#e2e8f0")
      .setHorizontalAlignment("center");

    const nowStr = Utilities.formatDate(new Date(), "Asia/Taipei", "yyyy/MM/dd HH:mm");
    reportSheet.getRange("A3:F3")
      .setValues([[data.sessionCount, data.totalTarget, data.totalExpectedAttendances, data.totalActualAttendances, data.overallRate, nowStr]])
      .setHorizontalAlignment("center");

    // 區塊一：教師歷次出席矩陣總表
    const dateCols = data.dates.length > 0 ? data.dates : ["目前狀態"];
    const matrixHeaders = ["教師姓名", "職務/標籤", "累計出席", "個人出席率"].concat(dateCols);
    const totalMatrixCols = matrixHeaders.length;

    reportSheet.getRange(5, 1, 1, totalMatrixCols)
      .setValues([matrixHeaders])
      .setFontWeight("bold")
      .setBackground("#1DB446")
      .setFontColor("#ffffff")
      .setHorizontalAlignment("center");

    let nextRow = 6;
    if (data.teacherMatrix.length > 0) {
      const matrixRows = [];
      const bgColors = [];
      const fontColors = [];
      const fontWeights = [];

      data.teacherMatrix.forEach(t => {
        const statusCells = data.dates.length > 0 ? t.cells : ["尚無紀錄"];
        const row = [t.name, t.group, `${t.attendedSessions}/${t.totalSessions}`, t.personalRate].concat(statusCells);
        matrixRows.push(row);

        const rowBg = ["#ffffff", "#ffffff", "#ffffff", "#ffffff"];
        const rowFg = ["#202124", "#5f6368", "#202124", "#202124"];
        const rowFw = ["bold", "normal", "bold", "bold"];

        statusCells.forEach(val => {
          if (val.startsWith("✅")) {
            rowBg.push("#d4edda");
            rowFg.push("#155724");
            rowFw.push("bold");
          } else if (val.startsWith("❌")) {
            rowBg.push("#f8d7da");
            rowFg.push("#721c24");
            rowFw.push("bold");
          } else {
            rowBg.push("#f8f9fa");
            rowFg.push("#6c757d");
            rowFw.push("normal");
          }
        });
        bgColors.push(rowBg);
        fontColors.push(rowFg);
        fontWeights.push(rowFw);
      });

      const matrixRange = reportSheet.getRange(6, 1, matrixRows.length, totalMatrixCols);
      matrixRange.setValues(matrixRows);
      matrixRange.setBackgrounds(bgColors);
      matrixRange.setFontColors(fontColors);
      matrixRange.setFontWeights(fontWeights);
      nextRow = 6 + matrixRows.length + 2;
    } else {
      nextRow = 8;
    }

    // 區塊二：所有同會議詳細簽到明細紀錄（依時間由新到舊）
    reportSheet.getRange(nextRow, 1)
      .setValue(`📋 所有【${data.meetingName}】歷史簽到明細紀錄 (共 ${data.detailRecords.length} 筆)`)
      .setFontSize(12)
      .setFontWeight("bold");
    nextRow++;

    const detailHeaders = ["開會日期", "簽到時間", "教師姓名", "職務/標籤", "簽到狀態", "簽到方式", "誤差距離"];
    reportSheet.getRange(nextRow, 1, 1, detailHeaders.length)
      .setValues([detailHeaders])
      .setFontWeight("bold")
      .setBackground("#007bff")
      .setFontColor("#ffffff")
      .setHorizontalAlignment("center");
    nextRow++;

    if (data.detailRecords.length > 0) {
      const detailRows = data.detailRecords.map(r => [
        r.dateKey, r.fullTime, r.name, r.group, r.status, r.method, r.dist
      ]);
      reportSheet.getRange(nextRow, 1, detailRows.length, detailHeaders.length).setValues(detailRows);
    }

    const maxCols = Math.max(totalMatrixCols, detailHeaders.length);
    reportSheet.autoResizeColumns(1, maxCols);
    try {
      ss.setActiveSheet(reportSheet);
    } catch (e) {}

    const sheetUrl = `${ss.getUrl()}#gid=${reportSheet.getSheetId()}`;
    return {
      success: true,
      sheetName: cleanSheetName,
      sheetUrl: sheetUrl,
      message: `🎉 已成功產生【${cleanSheetName}】歷次統計報表（共 ${data.sessionCount} 場、${data.detailRecords.length} 筆明細）！`
    };

  } catch (e) {
    return { success: false, message: "產生報表失敗：" + e.toString() };
  }
}
// ==========================================
// 🆕 最高系統管理員專屬：會議地點與時間設定 API
// ==========================================
function getMeetingSettingsData(myLineUserId) {
  if (!isSystemAdmin(myLineUserId)) {
    return { success: false, message: "⚠️ 權限不足，僅限最高系統管理員操作！" };
  }

  // 取得快取的最新會議設定
  const meetings = getCachedMeetings();
  return { success: true, meetings: meetings };
}

function saveMeetingSetting(myLineUserId, meetingData) {
  if (!isSystemAdmin(myLineUserId)) {
    return { success: false, message: "⚠️ 權限不足，僅限最高系統管理員操作！" };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("會議地點與時間設定");
  if (!sheet) return { success: false, message: "找不到「會議地點與時間設定」頁籤！" };

  const rowIndex = meetingData.rowIndex;
  const latVal = (meetingData.lat !== "" && meetingData.lat !== undefined && meetingData.lat !== null && !isNaN(Number(meetingData.lat))) ? Number(meetingData.lat) : "";
  const lngVal = (meetingData.lng !== "" && meetingData.lng !== undefined && meetingData.lng !== null && !isNaN(Number(meetingData.lng))) ? Number(meetingData.lng) : "";
  const radiusVal = (meetingData.radius !== "" && meetingData.radius !== undefined && meetingData.radius !== null && !isNaN(Number(meetingData.radius)) && Number(meetingData.radius) > 0) ? Number(meetingData.radius) : 100;
  const modeVal = meetingData.checkInMode || "純QR";

  const rowValues = [
    meetingData.name,
    meetingData.dateRule,
    meetingData.startTime,
    meetingData.endTime,
    meetingData.passcode,
    meetingData.status,
    meetingData.target || "全體",
    meetingData.meetingAdmins || "",
    modeVal,
    latVal,
    lngVal,
    radiusVal
  ];

  if (rowIndex && rowIndex > 1) {
    // 編輯現有會議 (A~L 共 12 欄)
    sheet.getRange(rowIndex, 1, 1, 12).setValues([rowValues]);
    clearMeetingCache(); // 清除快取
    return { success: true, message: `🎉 成功更新【${meetingData.name}】會議設定！` };
  } else {
    // 新增會議
    sheet.appendRow(rowValues);
    clearMeetingCache(); // 清除快取
    return { success: true, message: `🎉 成功新增【${meetingData.name}】會議設定！` };
  }
}

function toggleMeetingStatus(myLineUserId, rowIndex, newStatus) {
  if (!isSystemAdmin(myLineUserId)) {
    return { success: false, message: "⚠️ 權限不足，僅限最高系統管理員操作！" };
  }

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("會議地點與時間設定");
  if (!sheet) return { success: false, message: "找不到「會議地點與時間設定」頁籤！" };

  sheet.getRange(rowIndex, 6).setValue(newStatus); // 修改 F 欄啟用狀態
  clearMeetingCache(); // 清除快取
  return { success: true, message: `已將該會議切換為【${newStatus}】！` };
}