// ==================== ⚙️ 設定區 ====================
// ⚠️ 請務必填入您的 Google Drive 資料夾 ID (照片存這裡)
const ROOT_FOLDER_ID = "17q0GGRnInMZhwW-_Un3df5QLvVTqRxgH"; 

const SHEET_NAME_DATA = "訓練資料庫";
const SHEET_NAME_AUDIT = "稽核紀錄"; 

// =================================================

/* 🟢 1. 初始化試算表 */
function setupSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. 建立資料庫
  let sheetData = ss.getSheetByName(SHEET_NAME_DATA);
  if (!sheetData) {
    sheetData = ss.insertSheet(SHEET_NAME_DATA);
    const headers =['日期', '單位/層級', '地點', '訓練項目', '辦理場次', '參與人數', '備註', '建立時間', '資料夾連結', '封面圖連結'];
    sheetData.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold").setBackground("#e2e8f0");
    sheetData.setFrozenRows(1);
    // ★ 強制 A 欄 (日期) 為純文字，避免自動轉換格式
    sheetData.getRange("A:A").setNumberFormat("@");
  }

  // 2. 建立稽核表
  let sheetAudit = ss.getSheetByName(SHEET_NAME_AUDIT);
  if (!sheetAudit) {
    sheetAudit = ss.insertSheet(SHEET_NAME_AUDIT);
    const headers = ['年月', '單位', '狀態', '更新時間', '類型']; 
    sheetAudit.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight("bold").setBackground("#fff7ed");
    sheetAudit.setFrozenRows(1);
    // ★ 強制 A 欄 (年月) 為純文字
    sheetAudit.getRange("A:A").setNumberFormat("@");
  }
  
  return "初始化完成！";
}

/* 🔵 2. 接收請求 (POST) */
function doPost(e) {
  const lock = LockService.getScriptLock();
  // ★ 優化：使用 waitLock 等待 30 秒，提升多人使用穩定性
  try {
    lock.waitLock(30000); 
  } catch (e) {
    return jsonOut({ status: 'error', message: '系統忙碌中，請稍後再試' });
  }

  try {
    const req = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    // --- A. 儲存訓練資料 ---
    if (req.mode === 'append') {
      const sheet = ss.getSheetByName(SHEET_NAME_DATA);
      if (!sheet) return jsonOut({ status: 'error', message: '找不到工作表: ' + SHEET_NAME_DATA });

      const existingRows = sheet.getDataRange().getValues();
      const existingSignature = new Set();
      
      // 建立現有資料的指紋
      for (let i = 1; i < existingRows.length; i++) {
        const r = existingRows[i];
        const dateRaw = String(r[0]).replace(/^'/, '');
        existingSignature.add(`${dateRaw}_${r[1]}_${r[3]}`);
      }

      const newRows =[];
      let duplicateCount = 0;
      
      req.data.forEach(r => {
        const rawDate = String(r.date).replace(/^'/, '');
        const dateStr = "'" + rawDate; // 寫入時強制加單引號
        const signature = `${rawDate}_${r.unit}_${r.item}`;
        
        if (!existingSignature.has(signature)) {
          newRows.push([
            dateStr, r.unit, r.loc, r.item, r.session, r.people, r.note, 
            new Date(), "", ""
          ]);
          existingSignature.add(signature);
        } else {
          duplicateCount++;
        }
      });
      
      if (newRows.length > 0) {
        sheet.getRange(sheet.getLastRow() + 1, 1, newRows.length, newRows[0].length).setValues(newRows);
      }
      return jsonOut({ status: 'success', message: `成功儲存 ${newRows.length} 筆` + (duplicateCount > 0 ? ` (忽略 ${duplicateCount} 筆重複)` : "") });
    }

    // --- B. 上傳照片 ---
    if (req.mode === 'upload_image') {
      const d = req.data;
      const sheet = ss.getSheetByName(SHEET_NAME_DATA);
      const dateParts = parseDateStr(d.date); 
      
      // 消毒檔名與資料夾名
      const cleanItemName = String(d.item).replace(/\//g, "／").replace(/\\/g, "＼");
      const subFolderName = `${d.date}_${d.unit}_${cleanItemName}`;
      
      // 取得或建立資料夾
      const targetFolder = getOrCreateFolder(ROOT_FOLDER_ID, dateParts.ym, subFolderName);
      
      // 建立檔案
      const blob = Utilities.newBlob(Utilities.base64Decode(d.fileData), d.mimeType, d.fileName);
      const file = targetFolder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      
      const folderUrl = targetFolder.getUrl();
      const fileUrl = `https://lh3.googleusercontent.com/d/${file.getId()}`; 
      
      // 回寫連結到試算表
      updateSheetLinks(sheet, d, folderUrl, fileUrl);
      
      return jsonOut({ status: 'success', folderUrl: folderUrl, coverUrl: fileUrl });
    }

    // --- C. 更新稽核狀態 ---
    if (req.mode === 'update_audit') {
      const sheet = ss.getSheetByName(SHEET_NAME_AUDIT);
      const updates = req.data; 
      const rows = sheet.getDataRange().getValues();
      
      updates.forEach(item => {
        let foundIndex = -1;
        for (let i = 1; i < rows.length; i++) {
          const rowYM = String(rows[i][0]).replace(/^'/, '');
          if (rowYM == item.ym && rows[i][1] == item.unit) {
            foundIndex = i + 1;
            break;
          }
        }
        
        if (foundIndex > 0) {
          sheet.getRange(foundIndex, 3).setValue(1); 
          sheet.getRange(foundIndex, 4).setValue(new Date()); 
          sheet.getRange(foundIndex, 5).setValue(item.type); 
        } else {
          sheet.appendRow(["'" + item.ym, item.unit, 1, new Date(), item.type]);
        }
      });
      return jsonOut({ status: 'success', count: updates.length });
    }

    return jsonOut({ status: 'error', message: 'Unknown mode' });

  } catch (err) {
    return jsonOut({ status: 'error', message: err.toString() });
  } finally {
    lock.releaseLock();
  }
}

/* 🟢 3. 讀取資料 (GET) */
function doGet(e) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. 讀取歷史資料
  const sheetData = ss.getSheetByName(SHEET_NAME_DATA);
  let history =[];
  if (sheetData && sheetData.getLastRow() > 1) {
    const rows = sheetData.getDataRange().getValues();
    rows.shift(); 
    history = rows.map(r => ({ 
      date: String(r[0]).replace(/^'/, ''), 
      unit: r[1], 
      loc: r[2], 
      item: r[3], 
      session: r[4], 
      people: r[5], 
      note: r[6], 
      createdAt: r[7], 
      folderUrl: r[8], 
      coverUrl: r[9] 
    }));
  } // ✅ 這裡的 0 已經被我刪掉了！

  // 2. 讀取稽核狀態
  const sheetAudit = ss.getSheetByName(SHEET_NAME_AUDIT);
  let auditLogs =[];
  if (sheetAudit && sheetAudit.getLastRow() > 1) {
    const rows = sheetAudit.getDataRange().getValues();
    rows.shift();
    auditLogs = rows.filter(r => r[2] == 1).map(r => ({ 
      ym: String(r[0]).replace(/^'/, ''), 
      unit: r[1], 
      type: r[4] 
    }));
  }

  return jsonOut({ status: 'success', data: history, audit: auditLogs });
}

// === Helper Functions ===

function jsonOut(obj) { 
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); 
}

function updateSheetLinks(sheet, data, folderUrl, fileUrl) {
  const rows = sheet.getDataRange().getValues();
  // 從最後一筆往回找
  for (let i = rows.length - 1; i >= 1; i--) {
    const rowDate = String(rows[i][0]).replace(/^'/, '');
    const reqDate = String(data.date).replace(/^'/, '');
    
    if (rowDate === reqDate && rows[i][1] == data.unit && rows[i][3] == data.item) {
      sheet.getRange(i + 1, 9).setValue(folderUrl);
      sheet.getRange(i + 1, 10).setValue(fileUrl);
      break; 
    }
  }
}

function getOrCreateFolder(rootId, monthName, subFolderName) {
  const root = DriveApp.getFolderById(rootId);
  let monthFolder, targetFolder;
  
  const mIter = root.getFoldersByName(monthName);
  if (mIter.hasNext()) {
    monthFolder = mIter.next();
  } else {
    monthFolder = root.createFolder(monthName);
  }
  
  const tIter = monthFolder.getFoldersByName(subFolderName);
  if (tIter.hasNext()) {
    targetFolder = tIter.next();
  } else {
    targetFolder = monthFolder.createFolder(subFolderName);
    targetFolder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  }
  return targetFolder;
}

function parseDateStr(str) {
  str = String(str).replace(/^'/, '');
  let y = new Date().getFullYear();
  let m = new Date().getMonth() + 1;
  
  const match = str.match(/(\d+)[^\d]+(\d+)/);
  if (match) {
    let yearRaw = parseInt(match[1]);
    if (yearRaw < 1911) yearRaw += 1911;
    y = yearRaw;
    m = parseInt(match[2]);
  } else {
    const d = new Date(str);
    if (!isNaN(d.getTime())) { 
      y = d.getFullYear(); 
      m = d.getMonth() + 1; 
    }
  }
  
  const mm = m < 10 ? "0" + m : m;
  return { ym: `${y}-${mm}` };
}
// ==========================================
// 🛠️ 相簿修補神器：自動找回遺失的資料夾與封面圖
// ==========================================
function repairMissingImages() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("訓練資料庫");
  if (!sheet) {
    console.log("❌ 找不到「訓練資料庫」工作表");
    return;
  }
  
  const data = sheet.getDataRange().getValues();
  let repairFolderCount = 0;
  let repairCoverCount = 0;
  
  console.log("🔍 開始掃描遺失的連結...");

  // 從第 2 列開始往下掃描 (i=1)
  for (let i = 1; i < data.length; i++) {
    let dateStr = String(data[i][0]).replace(/^'/, '');
    let unit = data[i][1];
    let item = String(data[i][3]).replace(/\//g, "／").replace(/\\/g, "＼");
    
    let folderUrl = data[i][8]; // 第 I 欄 (資料夾連結)
    let coverUrl = data[i][9];  // 第 J 欄 (封面圖連結)
    
    // 預期的資料夾名稱格式 (例：115年4月6日_南港分隊_電動車救援...)
    let expectedFolderName = `${dateStr}_${unit}_${item}`.replace(/'/g, "\\'"); 
    
    // --- 情況 A：有資料夾連結，但缺少封面圖 ---
    if (folderUrl && !coverUrl) {
      try {
        let match = folderUrl.match(/folders\/([a-zA-Z0-9-_]+)/);
        if (match) {
          let folder = DriveApp.getFolderById(match[1]);
          let foundImage = getFirstImageLink(folder);
          if (foundImage) {
            sheet.getRange(i + 1, 10).setValue(foundImage); // 寫入 J 欄
            repairCoverCount++;
          }
        }
      } catch(e) { console.log(`讀取資料夾失敗 (第${i+1}列): ` + e.message); }
    }
    
    // --- 情況 B：連資料夾連結都空了 (但雲端硬碟裡可能已經建好資料夾了) ---
    else if (!folderUrl && !coverUrl && dateStr && unit) {
      try {
        // 在整個雲端硬碟搜尋這個名稱的資料夾
        let folders = DriveApp.searchFolders(`title = '${expectedFolderName}'`);
        if (folders.hasNext()) {
          let folder = folders.next();
          
          // 補上資料夾連結 (I欄)
          sheet.getRange(i + 1, 9).setValue(folder.getUrl()); 
          repairFolderCount++;
          
          // 順便補上封面圖連結 (J欄)
          let foundImage = getFirstImageLink(folder);
          if (foundImage) {
            sheet.getRange(i + 1, 10).setValue(foundImage);
            repairCoverCount++;
          }
        }
      } catch(e) { console.log(`搜尋資料夾失敗 (第${i+1}列): ` + e.message); }
    }
  }
  
  console.log(`✅ 修復完畢！`);
  console.log(`📂 成功找回 ${repairFolderCount} 個資料夾連結`);
  console.log(`🖼️ 成功補上 ${repairCoverCount} 張封面圖連結`);
}

// 輔助小工具：取得資料夾內第一張圖片的連結
function getFirstImageLink(folder) {
  let files = folder.getFiles();
  while (files.hasNext()) {
    let file = files.next();
    if (file.getMimeType().indexOf('image/') === 0) {
      return `https://lh3.googleusercontent.com/d/${file.getId()}`;
    }
  }
  return null; // 裡面沒照片
}