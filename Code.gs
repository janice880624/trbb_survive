// 換期時只要改這一行，名稱要跟試算表下方的分頁一模一樣
const MAIN_SHEET = '第20期-鐵人生存戰';

// 固定讀寫「指令碼屬性」SHEET_ID 指定的試算表，不受這支程式綁在哪份試算表影響。
// 編號不寫在這裡，因為 GitHub repo 是公開的，而試算表內有組長通行碼。
function openSheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (!id) throw new Error('尚未設定指令碼屬性 SHEET_ID');
  return SpreadsheetApp.openById(id.trim());
}

// 部署前在編輯器手動執行，從執行記錄確認讀到的是哪一份（只讀，不會改資料）
function checkSheet() {
  const ss = openSheet_();
  const sheet = ss.getSheetByName(MAIN_SHEET);
  if (!sheet) throw new Error('「' + ss.getName() + '」裡找不到分頁：' + MAIN_SHEET);
  const names = sheet.getRange(4, 2, sheet.getLastRow() - 3, 1).getValues().filter(r => String(r[0]).trim());
  Logger.log('試算表：' + ss.getName());
  Logger.log('網址：' + ss.getUrl());
  Logger.log('選手人數：' + names.length + '，第 1 週開始日：' + sheet.getRange(2, 29).getDisplayValue());
}

/**
 * 優化版 GET: 支援分段讀取以提升效能
 */
function doGet(e) {
  try {
    const action = e.parameter.action; // 取得行為參數

    // 戰況儀表板
    if (action === 'dashboard') return getDashboard_();

    // 0. 讀取請假週次
    if (action === 'leave') return getLeave_(e.parameter.name);

    const ss = openSheet_();
    const sheet = ss.getSheetByName(MAIN_SHEET);
    const lastRow = sheet.getLastRow();
    if (lastRow < 4) return createResponse([]);

    // 取得所有資料範圍
    const fullRange = sheet.getRange(4, 1, lastRow - 3, sheet.getLastColumn());
    const data = fullRange.getValues();

    // 1. 只取得名單 (用於快速啟動 App)
    if (action === 'members') {
      const list = data.map(row => ({
        group: row[0] ? row[0].toString().trim() : "未分組",
        name: row[1] ? row[1].toString().trim() : ""
      })).filter(item => item.name !== "");
      return createResponse(list);
    }

    // 2. 取得特定使用者的完整歷史數據 (用於回填編輯)
    if (action === 'user') {
      const targetName = e.parameter.name;
      const userRow = data.find(row => row[1].toString().trim() === targetName);
      if (!userRow) return createResponse({error: "User not found"});

      const participant = {
        group: userRow[0].toString().trim(),
        name: userRow[1].toString().trim(),
        weeklyRawData: {}
      };

      for (let w = 0; w < 11; w++) {
        let startIdx = 6 + (w * 22);
        let rawArr = [];
        for (let d = 0; d < 7; d++) {
          rawArr.push(userRow[startIdx + (d * 3)]);     // Swim
          rawArr.push(userRow[startIdx + (d * 3) + 1]); // Bike
          rawArr.push(userRow[startIdx + (d * 3) + 2]); // Run
        }
        participant.weeklyRawData[w + 1] = rawArr;
      }
      return createResponse(participant);
    }

    // 3. 取得英雄榜統計數據 (僅統計欄位，不含 210 格原始數據)
    if (action === 'leaderboard' || !action) {
      const result = data.map(row => {
        const stats = { group: row[0], name: row[1], weeklyStats: {} };
        for (let w = 0; w < 11; w++) {
          let startIdx = 6 + (w * 22);
          // 只抓取已累加好的 swim, bike, run 與次數 (第 22 格)
          // 這裡為了英雄榜計算，我們依然抓取加總後的數值
          let weekSwim = 0, weekBike = 0, weekRun = 0;
          for (let d = 0; d < 7; d++) {
            weekSwim += parseFloat(row[startIdx + (d * 3)]) || 0;
            weekBike += parseFloat(row[startIdx + (d * 3) + 1]) || 0;
            weekRun += parseFloat(row[startIdx + (d * 3) + 2]) || 0;
          }
          stats.weeklyStats[w + 1] = {
            swim: Number(weekSwim.toFixed(2)),
            bike: Number(weekBike.toFixed(2)),
            run: Number(weekRun.toFixed(2)),
            times: parseFloat(row[startIdx + 21]) || 0
          };
        }
        return stats;
      }).filter(item => item.name !== "");
      return createResponse(result);
    }

  } catch (e) {
    return createResponse({error: e.toString()});
  }
}

function createResponse(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}

/**
 * POST: 提交數據 (維持原樣)
 */
function doPost(e) {
  try {
    const params = JSON.parse(e.postData.contents);

    // 組長專區（只讀）
    if (params.action === 'team') return teamView_(params);

    // 請假 / 取消請假（不寫入回報資料）
    if (params.action === 'leave') return saveLeave_(params);

    const ss = openSheet_();
    const sheet = ss.getSheetByName(MAIN_SHEET);
    const data = sheet.getDataRange().getValues();
    const nameToFind = params.userName;
    const weekNum = params.weekNumber; 
    
    let rowIndex = -1;
    for (let i = 3; i < data.length; i++) {
      if (data[i][1] && data[i][1].toString().trim() === nameToFind.toString().trim()) {
        rowIndex = i + 1;
        break;
      }
    }

    if (rowIndex !== -1) {
      const rowValues = [];
      params.days.forEach(function(day) {
        const swimM = day.swim ? parseFloat(day.swim) : "";
        rowValues.push(swimM !== "" ? swimM / 1000 : "");
        rowValues.push(day.bike ? parseFloat(day.bike) : "");
        rowValues.push(day.run ? parseFloat(day.run) : "");
      });
      const startCol = 7 + (weekNum - 1) * 22; 
      sheet.getRange(rowIndex, startCol, 1, 21).setValues([rowValues]); 
      return ContentService.createTextOutput("Success").setMimeType(ContentService.MimeType.TEXT);
    }
    return ContentService.createTextOutput("Error").setMimeType(ContentService.MimeType.TEXT);
  } catch (err) {
    return ContentService.createTextOutput("Error: " + err.toString()).setMimeType(ContentService.MimeType.TEXT);
  }
}

// ===== 請假功能 =====
// 紀錄存在獨立分頁「請假紀錄」，不會動到原本的回報資料。
const LEAVE_SHEET = '請假紀錄';
const LEAVE_COLOR = '#f4a6a6'; // 請假週的底色

function leaveSheet_() {
  const ss = openSheet_();
  let sheet = ss.getSheetByName(LEAVE_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(LEAVE_SHEET, ss.getSheets().length); // 放在最後面
    sheet.appendRow(['姓名', '週次', '狀態', '更新時間', '原本底色']); // 週次：1=測試週，2=第1週
  }
  return sheet;
}

function getLeave_(name) {
  const rows = leaveSheet_().getDataRange().getValues().slice(1);
  const weeks = rows
    .filter(r => String(r[0]).trim() === String(name).trim() && r[2] === '請假')
    .map(r => Number(r[1]));
  return createResponse({ leaveFeature: true, weeks: weeks });
}

function saveLeave_(body) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = leaveSheet_();
    const rows = sheet.getDataRange().getValues();
    const name = String(body.userName).trim();
    const week = Number(body.weekNumber);
    const i = rows.findIndex((r, n) => n > 0 && String(r[0]).trim() === name && Number(r[1]) === week);
    const original = paintLeave_(name, week, body.leave, i > 0 ? rows[i] : null);
    const record = [name, week, body.leave ? '請假' : '取消', new Date(), original];
    if (i > 0) sheet.getRange(i + 1, 1, 1, 5).setValues([record]);
    else sheet.appendRow(record);
    SpreadsheetApp.flush();
    return createResponse({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

// 主表該週 22 格（21 格回報 + 次數）上色或還原，回傳上色前的底色
function paintLeave_(name, week, leave, oldRow) {
  const main = openSheet_().getSheetByName(MAIN_SHEET);
  const names = main.getRange(1, 2, main.getLastRow(), 1).getValues();
  const r = names.findIndex((row, n) => n >= 3 && String(row[0]).trim() === name);
  if (r < 0) throw new Error('找不到選手：' + name);

  const range = main.getRange(r + 1, 7 + (week - 1) * 22, 1, 22);
  const wasLeave = !!oldRow && oldRow[2] === '請假';
  const saved = oldRow && oldRow[4] ? String(oldRow[4]) : '';

  if (leave) {
    // 重複請假時保留最早記下的底色，避免把紅色當成原色
    const original = wasLeave && saved ? saved : JSON.stringify(range.getBackgrounds()[0]);
    range.setBackground(LEAVE_COLOR);
    return original;
  }
  if (wasLeave && saved) range.setBackgrounds([JSON.parse(saved)]);
  return '';
}

// ===== 組長專區 =====
const ROLE_SHEET = '組長權限';

function teamView_(body) {
  const ss = openSheet_();
  let roles = ss.getSheetByName(ROLE_SHEET);
  if (!roles) {
    roles = ss.insertSheet(ROLE_SHEET, ss.getSheets().length);
    roles.appendRow(['姓名', '組別（填「全部」可看所有組）', '通行碼']);
  }

  // 同一組通行碼可以有多列（一人管多組）
  const code = String(body.code || '').trim();
  const mine = roles.getDataRange().getValues().slice(1)
    .filter(r => code && String(r[2]).trim() === code);
  if (!mine.length) return createResponse({ teamFeature: true, ok: false });
  const allowed = mine.map(r => String(r[1]).trim());

  const week = Number(body.weekNumber);
  if (!(week >= 1 && week <= 11)) return createResponse({ teamFeature: true, ok: false });
  const start = 6 + (week - 1) * 22;

  const onLeave = leaveSheet_().getDataRange().getValues().slice(1)
    .filter(r => Number(r[1]) === week && r[2] === '請假')
    .map(r => String(r[0]).trim());

  const main = ss.getSheetByName(MAIN_SHEET);
  const data = main.getRange(4, 1, main.getLastRow() - 3, main.getLastColumn()).getValues();
  const members = data.map(row => {
    const name = String(row[1]).trim();
    const days = [];
    for (let d = 0; d < 7; d++) days.push(row.slice(start + d * 3, start + d * 3 + 3));
    return {
      group: String(row[0]).trim() || '未分組',
      name: name,
      leave: onLeave.indexOf(name) >= 0,
      times: parseFloat(row[start + 21]) || 0,
      days: days
    };
  }).filter(m => m.name && (allowed.indexOf('全部') >= 0 || allowed.indexOf(m.group) >= 0));

  return createResponse({ teamFeature: true, ok: true, members: members });
}

// ===== 戰況儀表板 =====
// 直接回傳分頁上看到的文字，公式與 C3 基準週都以試算表為準
function getDashboard_() {
  const sheet = openSheet_().getSheetByName('戰況儀表板');
  if (!sheet) return createResponse({ error: '找不到「戰況儀表板」分頁' });
  return createResponse({ dashboardFeature: true, rows: sheet.getDataRange().getDisplayValues() });
}
