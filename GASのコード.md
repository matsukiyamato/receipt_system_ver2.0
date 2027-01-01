/**
 * GAS 全体統合版 v13.0 (2026.02 最新仕様)
 * 【修正点】GCPクライアント認証情報の読み込み、DriveApp権限エラーの徹底回避
 */

// --- 1. スクリプトプロパティから認証情報を取得 ---
const scriptProperties = PropertiesService.getScriptProperties();
const CLIENT_ID = scriptProperties.getProperty('CLIENT_ID');
const CLIENT_SECRET = scriptProperties.getProperty('CLIENT_SECRET');

// ★重要：デフォルトのフォルダID
const PARENT_FOLDER_ID = '1Zmc6d5jTVXkyxZeCexfKBL_OZetP11HY'; 

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return createJsonResponse({ result: "error", message: "データが空です" });
    }
    var params = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    // アプリから folderId が送られてきた場合はそれを優先
    var targetFolderId = params.folderId || PARENT_FOLDER_ID;

    switch (params.method) {
      case 'signup': return handleSignup(ss, params);
      case 'login': return handleLogin(ss, params);
      case 'logout':
        appendLog(ss, params.userName, params.userId, "認証", "ログアウト", params.storeName);
        return createJsonResponse({ result: "success" });
      case 'delete_account': return handleDeleteAccount(ss, params);
      case 'save_receipt': return handleSaveReceipt(ss, params, targetFolderId); 
      case 'get_home_data': return handleGetHomeData(ss, params);
      case 'get_history': return handleGetHistory(ss);
      case 'get_logs': return handleGetLogs(ss);
      case 'get_log_categories': return getLogCategories(ss); 
      case 'export_csv': return handleExportCsv(ss, params);
      case 'get_available_months': return getAvailableMonths(ss);
      default:
        return createJsonResponse({ result: "error", message: "メソッド未定義: " + params.method });
    }
  } catch (err) {
    return createJsonResponse({ result: "error", message: "GAS内部エラー: " + err.toString() });
  }
}

// ==========================================
// 領収書保存 & 改良版Drive保存ロジック
// ==========================================
function handleSaveReceipt(ss, params, folderId) {
  try {
    var receiptData = params.data; 
    var base64Image = params.base64Image; 
    var storeName = params.storeName || "未設定";
    var userName = params.userName || "不明";
    
    var sheet = ss.getSheetByName('receipts') || ss.insertSheet('receipts');
    
    if (sheet.getLastRow() === 0) {
      sheet.appendRow(["取引年月日", "金額", "店舗名", "登録番号", "10%", "8%", "内容", "登録時刻", "画像URL", "登録者名", "ユーザーID", "Affiliated Store"]);
    }

    // --- 改良版 Google Drive保存処理 ---
    var driveImageUrl = "画像なし";
    if (base64Image) {
      try {
        driveImageUrl = saveImageToDrive(base64Image, receiptData, userName, folderId);
      } catch (imageErr) {
        driveImageUrl = "Driveエラー: " + imageErr.toString();
        console.error("Image Save Error: " + imageErr.toString());
      }
    }

    var rowData = [...receiptData];
    rowData[7] = Utilities.formatDate(new Date(), "JST", "yyyy/MM/dd HH:mm:ss"); 
    rowData[8] = driveImageUrl; 
    rowData[11] = storeName; 
    
    sheet.appendRow(rowData);
    appendLog(ss, rowData[9], rowData[10], "データ", "領収書・画像保存完了", storeName);
    
    updateStatisticsSheet(ss);
    
    return createJsonResponse({ result: "success", imageUrl: driveImageUrl });
  } catch (err) {
    return createJsonResponse({ result: "error", message: "保存失敗: " + err.toString() });
  }
}

/**
 * 画像保存ロジック（フォルダ自動生成対応）
 */
function saveImageToDrive(base64Data, receiptData, userName, folderId) {
  var parentFolder = DriveApp.getFolderById(folderId);
  
  var dateStr = receiptData[0] || "0000/00/00";
  var safeDate = dateStr.replace(/[\/\s:]/g, ""); 
  var amount = receiptData[1] || "0";
  var vendor = (receiptData[2] || "不明").replace(/[\\/:*?"<>|]/g, "");
  
  var year = dateStr.substring(0, 4) + "年";
  var month = dateStr.substring(5, 7) + "月";
  
  var yearFolder = getOrCreateFolder(parentFolder, year);
  var monthFolder = getOrCreateFolder(yearFolder, month);
  
  var fileName = safeDate + "_" + vendor + "_" + amount + "_" + userName + ".jpg";
  
  var decodedData = Utilities.base64Decode(base64Data);
  var blob = Utilities.newBlob(decodedData, "image/jpeg", fileName);
  var file = monthFolder.createFile(blob);
  
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  
  return file.getUrl();
}

function getOrCreateFolder(parent, folderName) {
  var folders = parent.getFoldersByName(folderName);
  if (folders.hasNext()) return folders.next();
  return parent.createFolder(folderName);
}

// ==========================================
// 統計シート更新ロジック
// ==========================================
function updateStatisticsSheet(ss) {
  var receiptSheet = ss.getSheetByName('receipts');
  if (!receiptSheet || receiptSheet.getLastRow() < 2) return;

  var statsSheet = ss.getSheetByName('統計') || ss.insertSheet('統計');
  var data = receiptSheet.getDataRange().getValues();
  var totals = {};

  for (var i = 1; i < data.length; i++) {
    var rawDate = data[i][0];
    if (!rawDate) continue;
    var d = new Date(rawDate);
    if (isNaN(d.getTime())) continue;
    var key = Utilities.formatDate(d, "JST", "yyyy-MM");
    var amount = Number(String(data[i][1]).replace(/[^0-9.-]+/g, "")) || 0;
    totals[key] = (totals[key] || 0) + amount;
  }

  var config = {
    2025: { col: 3, startRow: 3, totalCell: [9, 5] },
    2026: { col: 8, startRow: 3, totalCell: [9, 10] },
    2027: { col: 13, startRow: 3, totalCell: [9, 15] },
    2028: { col: 18, startRow: 3, totalCell: [9, 20] },
    2029: { col: 3, startRow: 19, totalCell: [25, 5] },
    2030: { col: 8, startRow: 19, totalCell: [25, 10] },
    2031: { col: 13, startRow: 19, totalCell: [25, 15] }
  };

  for (var year in config) {
    var conf = config[year];
    var yearTotal = 0;
    var monthValues = [];
    for (var m = 1; m <= 12; m++) {
      var mStr = (m < 10) ? "0" + m : "" + m;
      var val = totals[year + "-" + mStr] || 0;
      monthValues.push([val]);
      yearTotal += val;
    }
    statsSheet.getRange(conf.startRow, conf.col, 12, 1).setValues(monthValues);
    statsSheet.getRange(conf.totalCell[0], conf.totalCell[1]).setValue(yearTotal);
  }
}

// ==========================================
// 認証・ユーザー管理
// ==========================================
function handleSignup(ss, params) {
  var userSheet = ss.getSheetByName('users') || ss.insertSheet('users');
  if (userSheet.getLastRow() === 0) userSheet.appendRow(["ID", "名前", "メール", "パスワード", "国籍", "作成日時", "Affiliated Store"]);
  var newId = "U" + new Date().getTime();
  var store = params.storeName || "未設定";
  userSheet.appendRow([newId, params.name, params.email, params.password, params.nationality || "", Utilities.formatDate(new Date(), "JST", "yyyy/MM/dd HH:mm:ss"), store]);
  appendLog(ss, params.name, newId, "認証", "新規アカウント登録", store);
  return createJsonResponse({ result: "success", user: { id: newId, name: params.name, storeName: store } });
}

function handleLogin(ss, params) {
  var userSheet = ss.getSheetByName('users');
  if (!userSheet) return createJsonResponse({ result: "error", message: "ユーザーデータが存在しません" });
  var users = userSheet.getDataRange().getValues();
  for (var i = 1; i < users.length; i++) {
    if (String(users[i][2]).toLowerCase() === String(params.email).toLowerCase() && String(users[i][3]) === String(params.password)) {
      var store = users[i][6] || "未設定";
      appendLog(ss, users[i][1], users[i][0], "認証", "ログイン成功", store);
      return createJsonResponse({ result: "success", user: { id: users[i][0], name: users[i][1], storeName: store, email: users[i][2], nationality: users[i][4] } });
    }
  }
  return createJsonResponse({ result: "error", message: "メールまたはパスワードが違います" });
}

function handleDeleteAccount(ss, params) {
  var userSheet = ss.getSheetByName('users');
  if (!userSheet) return createJsonResponse({ result: "error" });
  var data = userSheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(params.userId)) {
      userSheet.getRange(i + 1, 4).setValue("DELETED_" + new Date().getTime());
      userSheet.getRange(i + 1, 2).setValue(data[i][1] + " (退会済)");
      appendLog(ss, params.userName, params.userId, "重要", "アカウント退会", params.storeName);
      return createJsonResponse({ result: "success" });
    }
  }
  return createJsonResponse({ result: "error" });
}

// ==========================================
// 履歴・ログ・CSV出力
// ==========================================
function handleGetHomeData(ss, params) {
  var receiptSheet = ss.getSheetByName('receipts');
  var userSheet = ss.getSheetByName('users');
  var stats = { today: 0, month: 0 };
  var recent = [];
  var storeName = "未設定";
  if (userSheet) {
    var userData = userSheet.getDataRange().getValues();
    for (var i = 1; i < userData.length; i++) {
      if (String(userData[i][0]) === String(params.userId)) {
        storeName = userData[i][6] || "未設定"; break;
      }
    }
  }
  if (receiptSheet && receiptSheet.getLastRow() > 1) {
    var data = receiptSheet.getDataRange().getValues();
    var displayValues = receiptSheet.getDataRange().getDisplayValues();
    var now = new Date();
    var todayStr = Utilities.formatDate(now, "JST", "yyyy/MM/dd");
    var currentMonthStr = Utilities.formatDate(now, "JST", "yyyy/MM");
    for (var i = 1; i < data.length; i++) {
      var amount = Number(String(data[i][1]).replace(/[^0-9.-]+/g, "")) || 0;
      var rDate = new Date(data[i][0]);
      if (isNaN(rDate.getTime())) continue;
      var rDateStr = Utilities.formatDate(rDate, "JST", "yyyy/MM/dd");
      var rMonthStr = Utilities.formatDate(rDate, "JST", "yyyy/MM");
      if (rDateStr === todayStr) stats.today += amount;
      if (rMonthStr === currentMonthStr) stats.month += amount;
      recent.push({ vendor: displayValues[i][2], amount: amount, userName: displayValues[i][9], receiptDate: displayValues[i][0], timestamp: displayValues[i][7] });
    }
    recent = recent.reverse().slice(0, 3);
  }
  return createJsonResponse({ result: "success", stats: stats, recent: recent, storeName: storeName });
}

function handleGetHistory(ss) {
  var sheet = ss.getSheetByName('receipts');
  var history = [];
  if (sheet && sheet.getLastRow() > 1) {
    var rows = sheet.getDataRange().getDisplayValues();
    for (var i = rows.length - 1; i >= 1; i--) {
      history.push({ receiptDate: rows[i][0], amount: rows[i][1], store: rows[i][2], scanDate: rows[i][7], imageUrl: rows[i][8], userName: rows[i][9], affiliatedStore: rows[i][11] });
    }
  }
  return createJsonResponse({ result: "success", history: history });
}

function handleGetLogs(ss) {
  var sheet = ss.getSheetByName('logs');
  var logs = [];
  if (sheet && sheet.getLastRow() > 1) {
    var rows = sheet.getDataRange().getDisplayValues();
    for (var i = rows.length - 1; i >= 1; i--) {
      logs.push({ timestamp: rows[i][0], userName: rows[i][1], userId: rows[i][2], category: rows[i][3], action: rows[i][4], affiliatedStore: rows[i][5] });
    }
  }
  return createJsonResponse({ result: "success", logs: logs });
}

function handleExportCsv(ss, params) {
  var receiptSheet = ss.getSheetByName('receipts');
  var targetYm = params.targetMonth;
  var data = receiptSheet.getDataRange().getValues();
  var filtered = [data[0]]; 
  for (var i = 1; i < data.length; i++) {
    var d = new Date(data[i][0]);
    if (Utilities.formatDate(d, "JST", "yyyy/MM") === targetYm) filtered.push(data[i]);
  }
  var newSheetName = "出力_" + targetYm.replace("/", "年") + "月分";
  var old = ss.getSheetByName(newSheetName); if (old) ss.deleteSheet(old);
  var newSheet = ss.insertSheet(newSheetName);
  newSheet.getRange(1, 1, filtered.length, filtered[0].length).setValues(filtered);
  appendLog(ss, params.userName, params.userId, "管理", "CSV出力シート作成: " + targetYm, params.storeName);
  return createJsonResponse({ result: "success", message: "作成完了" });
}

function getAvailableMonths(ss) {
  var sheet = ss.getSheetByName('receipts');
  var months = [];
  if (sheet && sheet.getLastRow() > 1) {
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      var d = new Date(data[i][0]);
      if (!isNaN(d.getTime())) {
        var ym = Utilities.formatDate(d, "JST", "yyyy/MM");
        if (months.indexOf(ym) === -1) months.push(ym);
      }
    }
  }
  return createJsonResponse({ result: "success", months: months.sort().reverse() });
}

/**
 * 改良版：手動実行時のエラー回避
 */
function getLogCategories(ss) {
  // 手動実行時は引数ssが空になるため取得し直す
  if (!ss) ss = SpreadsheetApp.getActiveSpreadsheet();
  
  var sheet = ss.getSheetByName('logs');
  var categories = ["すべて"];
  if (sheet && sheet.getLastRow() > 1) {
    var data = sheet.getRange(2, 4, sheet.getLastRow() - 1, 1).getValues();
    for (var i = 0; i < data.length; i++) {
      if (data[i][0] && categories.indexOf(data[i][0]) === -1) categories.push(data[i][0]);
    }
  }
  return createJsonResponse({ result: "success", categories: categories });
}

function appendLog(ss, name, id, category, action, store = "") {
  var logSheet = ss.getSheetByName('logs') || ss.insertSheet('logs');
  if (logSheet.getLastRow() === 0) logSheet.appendRow(["日時", "ユーザー名", "ユーザーID", "カテゴリ", "内容", "Affiliated Store"]);
  logSheet.appendRow([Utilities.formatDate(new Date(), "JST", "yyyy/MM/dd HH:mm:ss"), name || "不明", id || "---", category, action, store]);
}

function createJsonResponse(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}