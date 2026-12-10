/**
 * 設備借用／歸還後台（Google Apps Script API 版）
 */

var LIST_SHEET_NAME = "Equipment_List";
var LOG_SHEET_NAME  = "借還紀錄";
var USER_SHEET_NAME = "Users";

function doGet(e) {
  var params = (e && e.parameter) || {};
  var action = String(params.action || "borrow").toLowerCase().trim();

  // 1. 登入驗證
  if (action === "login") {
    var userId = String(params.user_id || "").trim();
    var password = String(params.password || "");
    return jsonOutput(verifyUser(userId, password));
  }

  // 2. 管理者驗證指定師生帳密並查詢其所有借還紀錄
  if (action === "admin_user_log") {
    var adminRole = String(params.admin_role || "").toLowerCase().trim();
    if (adminRole !== "admin") {
      return jsonOutput({ success: false, message: "權限不足，僅管理員可使用此功能。" });
    }
    var targetId = String(params.target_user_id || "").trim();
    var targetPass = String(params.target_password || "");
    var check = verifyUser(targetId, targetPass);
    if (!check.success) {
      return jsonOutput({ success: false, message: check.message });
    }
    var targetOperator = check.user.user_id + " " + check.user.name;
    var logs = getLog(500, "user", targetOperator);
    return jsonOutput({
      success: true,
      targetUser: check.user,
      records: logs.records
    });
  }

  // 3. 管理者代師生驗證帳密並執行手動借用／歸還
  if (action === "proxy_action") {
    var proxyAdminRole = String(params.admin_role || "").toLowerCase().trim();
    if (proxyAdminRole !== "admin") {
      return jsonOutput({ success: false, message: "權限不足，僅管理員可使用代借還功能。" });
    }
    var proxyUserId = String(params.target_user_id || "").trim();
    var proxyPassword = String(params.target_password || "");
    var proxyEqId = String(params.id || "").trim();
    var proxySubAction = String(params.sub_action || "borrow").toLowerCase().trim();

    if (!proxyEqId) {
      return jsonOutput({ success: false, message: "請輸入設備編號。" });
    }

    var userCheck = verifyUser(proxyUserId, proxyPassword);
    if (!userCheck.success) {
      return jsonOutput({ success: false, message: "師生帳密驗證失敗：" + userCheck.message });
    }

    var targetOperatorStr = userCheck.user.user_id + " " + userCheck.user.name;
    return jsonOutput(executeEquipmentAction(proxyEqId, proxySubAction, targetOperatorStr));
  }

  // 4. 管理者變更裝置狀態（支援故障原因 reason）
  if (action === "set_status") {
    var mgrRole = String(params.admin_role || "").toLowerCase().trim();
    if (mgrRole !== "admin") {
      return jsonOutput({ success: false, message: "權限不足，僅管理員可變更裝置狀態。" });
    }
    var targetEqId = String(params.id || "").trim();
    var newStatus = String(params.status || "").trim();
    var reason = String(params.reason || "").trim();
    var mgrName = String(params.operator || "管理員").trim();

    if (!targetEqId || !newStatus) {
      return jsonOutput({ success: false, message: "缺少設備編號或目標狀態。" });
    }
    if (newStatus !== "可借用" && newStatus !== "不可借用" && newStatus !== "借出中") {
      return jsonOutput({ success: false, message: "不支援的狀態：" + newStatus });
    }

    var lockStatus = LockService.getScriptLock();
    try {
      lockStatus.waitLock(10000);
      var ssS = SpreadsheetApp.getActiveSpreadsheet();
      var sheetS = ssS.getSheetByName(LIST_SHEET_NAME);
      if (!sheetS) return jsonOutput({ success: false, message: "找不到工作表：" + LIST_SHEET_NAME });

      var dataS = sheetS.getDataRange().getValues();
      for (var r = 1; r < dataS.length; r++) {
        if (String(dataS[r][0] || "").trim() === targetEqId) {
          var eqN = String(dataS[r][1] || "");
          var eqB = String(dataS[r][4] || "");
          sheetS.getRange(r + 1, 3).setValue(newStatus);

          var statusLabel = newStatus;
          if (newStatus === "不可借用" && reason) {
            statusLabel = "不可借用（原因：" + reason + "）";
          }

          appendLog(ssS, targetEqId, eqN, eqB, "狀態變更", statusLabel, mgrName);
          return jsonOutput({
            success: true,
            id: targetEqId,
            status: newStatus,
            reason: reason,
            message: "已將設備 " + targetEqId + " 狀態更新為「" + statusLabel + "」。"
          });
        }
      }
      return jsonOutput({ success: false, message: "找不到編號：" + targetEqId });
    } catch (errS) {
      return jsonOutput({ success: false, message: "狀態更新失敗：" + errS.message });
    } finally {
      lockStatus.releaseLock();
    }
  }

  // 5. 設備清單查詢（僅 admin 可取得全校設備清單）
  if (action === "list") {
    var reqRole = String(params.role || "").toLowerCase().trim();
    if (reqRole !== "admin") {
      return jsonOutput({
        success: false,
        code: "FORBIDDEN",
        message: "權限不足，僅管理員可查看全校設備總覽。"
      });
    }
    return jsonOutput(getEquipmentList());
  }

  // 6. 借還紀錄查詢（admin 看全部；非 admin 嚴格只看自己）
  if (action === "log") {
    var rawLimit = parseInt(params.limit, 10);
    var limit = isNaN(rawLimit) ? 100 : Math.max(1, Math.min(rawLimit, 500));
    var role = String(params.role || "").toLowerCase().trim();
    var operator = String(params.operator || "").trim();
    return jsonOutput(getLog(limit, role, operator));
  }

  // 7. 一般借用／歸還
  var equipmentId = String(params.id || "").trim();
  if (!equipmentId) {
    return jsonOutput({
      success: false,
      code: "MISSING_ID",
      message: "請提供設備編號。"
    });
  }

  var operatorInfo = String(params.operator || "").trim();
  if (!operatorInfo) {
    return jsonOutput({
      success: false,
      code: "MISSING_OPERATOR",
      message: "缺少操作人員資訊，請先登入。"
    });
  }

  return jsonOutput(executeEquipmentAction(equipmentId, action, operatorInfo));
}

function executeEquipmentAction(equipmentId, action, operatorInfo) {
  var lock = LockService.getScriptLock();

  try {
    lock.waitLock(10000);

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(LIST_SHEET_NAME);
    if (!sheet) {
      return {
        success: false,
        code: "SHEET_NOT_FOUND",
        message: "找不到工作表：" + LIST_SHEET_NAME
      };
    }

    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0] || "").trim() === equipmentId) {
        var currentStatus = String(data[i][2] || "").trim();
        var eqName = String(data[i][1] || "");
        var eqBrand = String(data[i][4] || "");
        var statusCell = sheet.getRange(i + 1, 3); // C 欄：狀態

        if (action === "borrow") {
          if (currentStatus === "可借用") {
            statusCell.setValue("借出中");
            appendLog(ss, equipmentId, eqName, eqBrand, "借用", "借出中", operatorInfo);
            return {
              success: true,
              code: "BORROW_SUCCESS",
              status: "借出中",
              message: "借用成功\n" + equipmentId + " " + eqBrand + " " + eqName + "\n借用人：" + operatorInfo
            };
          } else {
            return {
              success: false,
              code: "INVALID_STATUS_BORROW",
              status: currentStatus,
              message: "無法借用，目前狀態：" + currentStatus
            };
          }
        }

        if (action === "return") {
          if (currentStatus !== "借出中") {
            return {
              success: false,
              code: "INVALID_STATUS_RETURN",
              status: currentStatus,
              message: "無法歸還，目前狀態：" + currentStatus
            };
          }

          var lastBorrower = getLastBorrower(ss, equipmentId);
          if (lastBorrower && lastBorrower !== operatorInfo) {
            return {
              success: false,
              code: "PROXY_RETURN_DENIED",
              holder: lastBorrower,
              message: "歸還失敗，原借用人為：" + lastBorrower
            };
          }

          statusCell.setValue("可借用");
          appendLog(ss, equipmentId, eqName, eqBrand, "歸還", "可借用", operatorInfo);
          return {
            success: true,
            code: "RETURN_SUCCESS",
            status: "可借用",
            message: "歸還成功\n" + equipmentId + " " + eqBrand + " " + eqName + "\n歸還人：" + operatorInfo
          };
        }

        return {
          success: false,
          code: "UNKNOWN_ACTION",
          message: "未知的動作：" + action
        };
      }
    }

    return {
      success: false,
      code: "NOT_FOUND",
      message: "找不到編號：" + equipmentId
    };
  } catch (err) {
    return {
      success: false,
      code: "SERVER_ERROR",
      message: "系統錯誤：" + err.message
    };
  } finally {
    lock.releaseLock();
  }
}

function getLastBorrower(ss, equipmentId) {
  var logSheet = ss.getSheetByName(LOG_SHEET_NAME);
  if (!logSheet || logSheet.getLastRow() < 2) return "";

  var data = logSheet.getDataRange().getValues();
  for (var i = data.length - 1; i >= 1; i--) {
    var rowId = String(data[i][1] || "").trim();
    var rowAction = String(data[i][4] || "").trim();
    if (rowId === String(equipmentId).trim() && rowAction === "借用") {
      return String(data[i][6] || "").trim();
    }
  }
  return "";
}

function verifyUser(userId, password) {
  if (!userId || !password) {
    return { success: false, message: "請輸入帳號與密碼" };
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(USER_SHEET_NAME);
  if (!sheet) {
    return { success: false, message: "找不到工作表「" + USER_SHEET_NAME + "」" };
  }

  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    var rowId = String(data[i][0] || "").trim();
    if (rowId === userId) {
      var rowName = String(data[i][1] || "").trim();
      var rowRole = String(data[i][2] || "").trim();
      var rowStatus = String(data[i][3] || "").trim();
      var rowPass = String(data[i][4] || "");

      if (rowStatus === "不啟用") {
        return { success: false, message: "此帳號已停用" };
      }
      if (rowPass === password) {
        return {
          success: true,
          user: {
            user_id: rowId,
            name: rowName,
            role: rowRole
          }
        };
      } else {
        return { success: false, message: "密碼錯誤" };
      }
    }
  }
  return { success: false, message: "找不到此帳號：" + userId };
}

function jsonOutput(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getEquipmentList() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(LIST_SHEET_NAME);
  if (!sheet) return { success: true, updatedAt: formatTime(new Date()), items: [] };

  var data = sheet.getDataRange().getValues();
  var items = [];
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0] || "").trim() === "") continue;
    items.push({
      id: String(data[i][0]).trim(),
      name: String(data[i][1] || ""),
      status: String(data[i][2] || "").trim(),
      brand: String(data[i][4] || "")
    });
  }
  return { success: true, updatedAt: formatTime(new Date()), items: items };
}

function getLog(limit, role, operator) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var logSheet = ss.getSheetByName(LOG_SHEET_NAME);
  if (!logSheet || logSheet.getLastRow() < 2) return { success: true, records: [] };

  var isAdmin = (role === "admin");
  if (!isAdmin && !operator) {
    return { success: true, records: [] };
  }

  var data = logSheet.getDataRange().getValues();
  var records = [];

  for (var i = data.length - 1; i >= 1; i--) {
    var op = String(data[i][6] || "").trim();
    if (!isAdmin && op !== operator) {
      continue;
    }
    records.push({
      time: data[i][0] instanceof Date ? formatTime(data[i][0]) : String(data[i][0] || ""),
      id: String(data[i][1] || ""),
      name: String(data[i][2] || ""),
      brand: String(data[i][3] || ""),
      action: String(data[i][4] || ""),
      status: String(data[i][5] || ""),
      operator: op
    });
    if (records.length >= limit) break;
  }
  return { success: true, records: records };
}

function appendLog(ss, equipmentId, eqName, eqBrand, actionText, newStatus, operatorInfo) {
  var logSheet = ss.getSheetByName(LOG_SHEET_NAME);

  if (!logSheet) {
    logSheet = ss.insertSheet(LOG_SHEET_NAME);
    logSheet.appendRow(["時間", "設備編號", "名稱", "廠牌", "動作", "更新後狀態", "操作人員"]);
    logSheet.getRange(1, 1, 1, 7).setFontWeight("bold");
    logSheet.setFrozenRows(1);
    logSheet.setColumnWidth(1, 160);
  }

  logSheet.appendRow([new Date(), String(equipmentId), eqName, eqBrand, actionText, newStatus, operatorInfo]);
  logSheet.getRange(logSheet.getLastRow(), 1).setNumberFormat("yyyy/MM/dd HH:mm:ss");
}

function formatTime(d) {
  return Utilities.formatDate(d, Session.getScriptTimeZone(), "yyyy/MM/dd HH:mm:ss");
}
