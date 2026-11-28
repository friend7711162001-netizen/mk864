/**
 * 宿管家民宿管理儀表板 - 後端指令碼 (Google Apps Script)
 * 
 * 使用說明：
 * 1. 在 Google 試算表中，點選「擴充功能」 > 「Apps Script」。
 * 2. 將此檔案的內容完整貼入。
 * 3. 點選「部署」 > 「新增部署」。
 * 4. 類型選擇「網頁應用程式」。
 * 5. 「誰可以用有權存取」設定為「任何人」(Anyone)，「執行身分」設定為「我」(Me)。
 * 6. 部署後複製「網頁應用程式 URL」，將其填入前端的 `config.js` 中。
 * 7. 第一次部署後，可以在網頁端點選「初始化工作表」按鈕，或手動在 GAS 中執行 `initSheets` 函式以自動建立所有工作表。
 */

// 預設收件信箱（多組信箱以逗號分隔）
const DEFAULT_EMAIL = "service@yaling-hotel.tw, yu@yaling-hotel.tw";

// 要連動的 Google 日曆 ID（留空字串 "" 代表使用此帳號的主日曆；若要指定特定日曆，請填入該日曆的 ID）
const CALENDAR_ID = "";

// 系統登入密碼 (必須與前端 config.js 中的密碼保持一致)
const LOGIN_PASSWORD = "496527";

/**
 * 驗證前端傳來的密碼是否正確
 */
function checkAuth(e) {
  let clientPassword = "";
  if (e && e.parameter && e.parameter.password) {
    clientPassword = e.parameter.password;
  } else if (e && e.postData && e.postData.contents) {
    try {
      const data = JSON.parse(e.postData.contents);
      clientPassword = data.password;
    } catch(err) {}
  }
  return clientPassword === LOGIN_PASSWORD;
}

/**
 * 處理 GET 請求：讀取所有工作表的資料並回傳 JSON
 */
function doGet(e) {
  // 驗證存取密碼
  if (!checkAuth(e)) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: '密碼錯誤，拒絕存取！' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // 取得各個工作表，若不存在則回傳空陣列
    const todos = getSheetData(ss.getSheetByName('待辦清單'), true);
    const shuttle = getSheetData(ss.getSheetByName('接送機'), true);
    const dailyChecklist = getSheetData(ss.getSheetByName('每日檢點'), true);
    const dailyTasks = getSheetData(ss.getSheetByName('每日任務'), false); // 任務不需要 ID 欄位對應
    const deposits = getSheetData(ss.getSheetByName('訂金表'), false); // 訂金以訂編為主鍵
    const routineConfig = getSheetData(ss.getSheetByName('例行項目配置'), false);
    const timeZone = ss.getSpreadsheetTimeZone();

    // 確保「固定排程」工作表存在並讀取規則
    const recurringRules = ensureRecurringSheet(ss);

    // 取得 Google 日曆行程（過去 30 天 ~ 未來 120 天），若尚未授權日曆權限不影響其餘資料同步
    let calendarEvents = [];
    let calendarError = "";
    try {
      calendarEvents = getCalendarEventsRange(-30, 120, timeZone);
    } catch (calErr) {
      calendarError = calErr.toString();
    }

    // 取得 Google 日曆「工作」(Google Tasks)（過去 30 天 ~ 未來 120 天），並自動補齊未來固定事項至 Google 日曆
    let googleTasks = [];
    let tasksError = "";
    try {
      const tasksResult = getGoogleTasksRange(-30, 120, timeZone);
      googleTasks = tasksResult.tasks;
      tasksError = tasksResult.error;
      if (!tasksError && recurringRules.length > 0) {
        syncRecurringRulesToTasks(recurringRules, googleTasks, timeZone);
      }
    } catch (taskErr) {
      tasksError = taskErr.toString();
    }

    const result = {
      status: 'success',
      data: {
        todos: todos,
        shuttle: shuttle,
        dailyChecklist: dailyChecklist,
        dailyTasks: dailyTasks,
        deposits: deposits,
        routineConfig: routineConfig,
        recurringRules: recurringRules,
        calendarEvents: calendarEvents,
        calendarError: calendarError,
        googleTasks: googleTasks,
        tasksError: tasksError
      }
    };
    
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * 處理 POST 請求：處理新增、修改、刪除與發送郵件等操作
 */
function doPost(e) {
  // 驗證存取密碼
  if (!checkAuth(e)) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: '密碼錯誤，拒絕存取！' }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  try {
    const params = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const action = params.action;
    
    let result = { status: 'success' };
    
    switch (action) {
      case 'initSheets':
        initSheets();
        result.message = '工作表初始化成功';
        break;
        
      case 'saveTodo':
        saveRow('待辦清單', params.data, 'ID');
        break;
      case 'deleteTodo':
        deleteRow('待辦清單', params.id, 'ID');
        break;
        
      case 'saveShuttle':
        saveRow('接送機', params.data, 'ID');
        break;
      case 'deleteShuttle':
        deleteRow('接送機', params.id, 'ID');
        break;
        
      case 'saveDailyCheck':
        saveRow('每日檢點', params.data, 'ID');
        break;
        
      case 'saveDailyTask':
        // 每日任務由「日期」與「任務名稱」共同決定唯一性
        saveDailyTaskRow(params.data);
        break;
        
      case 'saveDeposit':
        saveRow('訂金表', params.data, '訂編');
        break;
      case 'deleteDeposit':
        deleteRow('訂金表', params.id, '訂編');
        break;
        
      case 'saveRoutineConfigItem':
        saveRow('例行項目配置', { '項目名稱': params.name }, '項目名稱');
        break;
      case 'deleteRoutineConfigItem':
        deleteRow('例行項目配置', params.name, '項目名稱');
        break;
        
      case 'sendShuttleEmail':
        sendShuttleEmail(params.date, params.email || DEFAULT_EMAIL);
        result.message = '郵件發送成功';
        break;

      case 'addCalendarEvent':
        result.event = addCalendarEvent(params.data, ss.getSpreadsheetTimeZone());
        result.message = '行事曆行程新增成功';
        break;

      case 'deleteCalendarEvent':
        deleteCalendarEvent(params.id, params.date);
        result.message = '行事曆行程刪除成功';
        break;

      case 'addGoogleTask':
        result.task = addGoogleTask(params.data);
        result.message = '工作項目新增成功';
        break;

      case 'toggleGoogleTask':
        toggleGoogleTask(params.taskListId, params.taskId, params.completed);
        result.message = '工作狀態更新成功';
        break;

      case 'deleteGoogleTask':
        deleteGoogleTask(params.taskListId, params.taskId);
        result.message = '工作項目刪除成功';
        break;

      case 'saveRecurringRule':
        const saveRecRes = saveRecurringRuleAndSync(ss, params.data, params.oldRule || null);
        result.recurringRules = saveRecRes.recurringRules;
        result.googleTasks = saveRecRes.googleTasks;
        result.message = '固定事項已儲存並同步至 Google 日曆';
        break;

      case 'deleteRecurringRule':
        const delRecRes = deleteRecurringRuleAndSync(ss, params.id, params.rule || null);
        result.recurringRules = delRecRes.recurringRules;
        result.googleTasks = delRecRes.googleTasks;
        result.message = '固定事項已刪除並同步清理日曆';
        break;
        
      default:
        throw new Error('未知的操作指令：' + action);
    }
    
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * 自動初始化工作表與欄位標題
 */
function initSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. 待辦清單
  let todoSheet = ss.getSheetByName('待辦清單');
  if (!todoSheet) {
    todoSheet = ss.insertSheet('待辦清單');
    todoSheet.appendRow(['ID', '內容', '是否完成', '建立時間']);
  }
  
  // 2. 接送機
  let shuttleSheet = ss.getSheetByName('接送機');
  if (!shuttleSheet) {
    shuttleSheet = ss.insertSheet('接送機');
    shuttleSheet.appendRow(['ID', '類型', '日期', '飯店', '房號', '姓名', '電話', '起飛時間', '送機時間', '班次/航班', '航班', '人數', '備註', '司機', '是否確認', '入住天數']);
  } else {
    // 檢查是否已存在入住天數欄位，若無則補上
    const headers = shuttleSheet.getDataRange().getValues()[0];
    if (headers.indexOf('入住天數') === -1) {
      shuttleSheet.getRange(1, headers.length + 1).setValue('入住天數');
    }
  }
  
  // 3. 每日檢點 (房況)
  let dailySheet = ss.getSheetByName('每日檢點');
  if (!dailySheet) {
    dailySheet = ss.insertSheet('每日檢點');
    dailySheet.appendRow(['ID', '日期', '房號', '人數', '明日早餐', '時間', '清/不清', '民宿送機', '續退', '是否確認', '備註']);
  }

  // 4. 每日任務狀態
  let dailyTasksSheet = ss.getSheetByName('每日任務');
  if (!dailyTasksSheet) {
    dailyTasksSheet = ss.insertSheet('每日任務');
    dailyTasksSheet.appendRow(['日期', '任務名稱', '是否完成']);
  }
  
  // 5. 訂金表
  let depositSheet = ss.getSheetByName('訂金表');
  if (!depositSheet) {
    depositSheet = ss.insertSheet('訂金表');
    depositSheet.appendRow(['訂編', '匯款日期', '入住日', '姓名', '金額', '訂/尾', '匯編', '狀態']);
  }

  // 6. 例行項目配置
  let routineConfigSheet = ss.getSheetByName('例行項目配置');
  if (!routineConfigSheet) {
    routineConfigSheet = ss.insertSheet('例行項目配置');
    routineConfigSheet.appendRow(['項目名稱']);
    // 寫入預設的 17 項例行任務
    const defaultTasks = [
      "續住整理", "補樓梯間備品", "通知洗衣廠", "通知清潔人員",
      "行程船票開立", "傳明日接送機表", "預訂明日早餐", "與客核對接送機",
      "點錢", "傳明日入住資訊", "KEY訂金", "刷卡機結帳",
      "開入住小白單", "KEY行程", "大小毛歸位", "KEY洗衣單", "準備床被單"
    ];
    defaultTasks.forEach(task => {
      routineConfigSheet.appendRow([task]);
    });
  }

  // 7. 固定排程 (自動同步至 Google 日曆工作)
  ensureRecurringSheet(ss);
}

/**
 * 輔助函式：取得指定工作表的資料並轉換為 JSON 物件陣列
 */
function getSheetData(sheet, hasDateObj) {
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return []; // 只有標題列
  
  const headers = data[0];
  const rows = [];
  // 使用試算表本體的時區，防止與 Script 預設時區不一致導致的日期時差偏移
  const timeZone = sheet.getParent().getSpreadsheetTimeZone();
  
  for (let i = 1; i < data.length; i++) {
    const row = {};
    for (let j = 0; j < headers.length; j++) {
      let value = data[i][j];
      
      // 強制對「日期」欄位進行萬用格式化
      if (headers[j] === "日期") {
        let dateObj = null;
        if (value instanceof Date) {
          dateObj = value;
        } else if (typeof value === 'number') {
          // 處理 Google 試算表數值型日期序號 (46201 等)
          dateObj = new Date((value - 25569) * 86400000);
        } else if (typeof value === 'string' && value.trim() !== "") {
          // 處理斜線或橫線字串型日期
          dateObj = new Date(value.replace(/-/g, "/"));
        }
        
        if (dateObj && !isNaN(dateObj.getTime())) {
          value = Utilities.formatDate(dateObj, timeZone, "yyyy-MM-dd");
        } else {
          value = value ? value.toString() : "";
        }
      } else if (headers[j].indexOf("時間") !== -1) {
        // 若欄位名稱包含「時間」關鍵字，不論是 Date 物件還是被污染的字串，皆強制提取並格式化為時分 HH:mm
        if (value instanceof Date) {
          value = Utilities.formatDate(value, timeZone, "HH:mm");
        } else if (value !== null && value !== undefined) {
          const valStr = value.toString().trim();
          const timeMatch = valStr.match(/(\d{1,2}):(\d{2})(?::\d{2})?/);
          if (timeMatch) {
            const hours = timeMatch[1].padStart(2, '0');
            const minutes = timeMatch[2];
            value = hours + ":" + minutes;
          } else {
            value = valStr;
          }
        }
      } else if (value instanceof Date) {
        // 其他 Date 欄位，如果在試算表時區時分秒為 00:00:00，只保留日期部分
        const timeStr = Utilities.formatDate(value, timeZone, "HH:mm:ss");
        if (timeStr === "00:00:00") {
          value = Utilities.formatDate(value, timeZone, "yyyy-MM-dd");
        } else {
          value = Utilities.formatDate(value, timeZone, "yyyy-MM-dd HH:mm:ss");
        }
      }
      row[headers[j]] = value;
    }
    rows.push(row);
  }
  return rows;
}

/**
 * 輔助函式：新增或更新工作表中的某一行資料 (依據 Key 鍵值判斷)
 */
function saveRow(sheetName, rowData, keyName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error('找不到工作表：' + sheetName);
  
  let data = sheet.getDataRange().getValues();
  let headers = data[0];
  
  // 自動更新結構：如果是接送機工作表，且沒有「航班」欄位，自動加上！
  if (sheetName === '接送機' && headers.indexOf('航班') === -1) {
    const idx = headers.indexOf('班次/航班');
    if (idx !== -1) {
      sheet.insertColumnAfter(idx + 1);
      sheet.getRange(1, idx + 2).setValue('航班');
      // 重新讀取最新的 headers 和 data
      data = sheet.getDataRange().getValues();
      headers = data[0];
    }
  }
  
  const keyIndex = headers.indexOf(keyName);
  if (keyIndex === -1) throw new Error('在工作表 ' + sheetName + ' 中找不到 Key 欄位：' + keyName);
  
  // 組合要寫入的陣列資料
  const newRowValues = headers.map(h => {
    let val = rowData[h];
    if (val === undefined) return "";
    
    // 如果是字串且以 0 開頭後面全是數字（且長度大於 1），加上單引號前綴以防止 Google 試算表吃掉開頭的 0
    if (typeof val === 'string' && /^0\d+$/.test(val)) {
      return "'" + val;
    }
    return val;
  });
  
  const keyValue = rowData[keyName];
  let foundIndex = -1;
  
  // 尋找是否已有相同 Key 的資料列
  for (let i = 1; i < data.length; i++) {
    if (data[i][keyIndex].toString() === keyValue.toString()) {
      foundIndex = i + 1; // 轉為 1-based index
      break;
    }
  }
  
  if (foundIndex !== -1) {
    // 找到重複的 Key，進行更新
    const range = sheet.getRange(foundIndex, 1, 1, headers.length);
    range.setValues([newRowValues]);
  } else {
    // 未找到，新增一行
    sheet.appendRow(newRowValues);
  }
}

/**
 * 輔助編寫：針對每日任務（複合鍵：日期 + 任務名稱）進行更新或新增
 */
function saveDailyTaskRow(rowData) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('每日任務');
  if (!sheet) return;
  
  const data = sheet.getDataRange().getValues();
  let foundIndex = -1;
  const timeZone = ss.getSpreadsheetTimeZone(); // 使用試算表時區，防止時差偏移
  
  // 比對日期與任務名稱
  for (let i = 1; i < data.length; i++) {
    let cellVal = data[i][0];
    let rowDate = "";
    
    // 萬用解析試算表單元格日期
    let dateObj = null;
    if (cellVal instanceof Date) {
      dateObj = cellVal;
    } else if (typeof cellVal === 'number') {
      dateObj = new Date((cellVal - 25569) * 86400000);
    } else if (typeof cellVal === 'string' && cellVal.trim() !== "") {
      dateObj = new Date(cellVal.replace(/-/g, "/"));
    }
    
    if (dateObj && !isNaN(dateObj.getTime())) {
      rowDate = Utilities.formatDate(dateObj, timeZone, "yyyy-MM-dd");
    } else {
      rowDate = cellVal ? cellVal.toString() : "";
    }
    
    if (rowDate === rowData.日期 && data[i][1].toString() === rowData.任務名稱.toString()) {
      foundIndex = i + 1;
      break;
    }
  }
  
  const rowValues = [rowData.日期, rowData.任務名稱, rowData.是否完成];
  if (foundIndex !== -1) {
    sheet.getRange(foundIndex, 1, 1, 3).setValues([rowValues]);
  } else {
    sheet.appendRow(rowValues);
  }
}

/**
 * 輔助函式：刪除指定工作表中的某一行資料
 */
function deleteRow(sheetName, keyValue, keyName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) throw new Error('找不到工作表：' + sheetName);
  
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const keyIndex = headers.indexOf(keyName);
  if (keyIndex === -1) throw new Error('找不到 Key 欄位：' + keyName);
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][keyIndex].toString() === keyValue.toString()) {
      sheet.deleteRow(i + 1);
      return;
    }
  }
  throw new Error('找不到要刪除的資料，Key：' + keyValue);
}

/**
 * 核心功能：發送接送機時刻表郵件
 */
function sendShuttleEmail(dateStr, targetEmail) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('接送機');
  if (!sheet) throw new Error('找不到「接送機」工作表');
  
  const allData = getSheetData(sheet, true);
  
  // 篩選出指定日期的接送機資料
  const dayList = allData.filter(row => row.日期 === dateStr);
  
  const arrivals = dayList.filter(row => row.類型 === '接機');
  const departures = dayList.filter(row => row.類型 === '送機');
  
  // 產生 HTML 郵件內容
  let htmlBody = `
    <div style="font-family: 'Microsoft JhengHei', sans-serif; max-width: 800px; margin: 0 auto; color: #333; padding: 20px; background-color: #F8F6F0; border-radius: 8px;">
      <div style="background-color: #4A6B5D; color: white; padding: 15px 20px; border-radius: 6px 6px 0 0; margin-bottom: 20px;">
        <h2 style="margin: 0; font-size: 20px; font-weight: normal; letter-spacing: 1px;">民宿接送機</h2>
        <p style="margin: 5px 0 0 0; font-size: 20px; opacity: 0.9;">日期：${dateStr}</p>
      </div>
  `;
  
  // --- 接機表格 ---
  htmlBody += `<h3 style="color: #4A6B5D; border-left: 4px solid #4A6B5D; padding-left: 10px; margin-top: 25px;">🛬 ${dateStr}接機清單 (${arrivals.length} 筆)</h3>`;
  if (arrivals.length === 0) {
    htmlBody += `<p style="color: #666; font-style: italic; padding: 10px;">無接機行程。</p>`;
  } else {
    htmlBody += `
      <div style="overflow-x: auto;">
        <table style="width: 100%; border-collapse: collapse; background-color: white; font-size: 13px; margin-bottom: 15px; border-radius: 4px; overflow: hidden; box-shadow: 0 1px 3px rgba(0,0,0,0.1);">
          <thead>
            <tr style="background-color: #EAECE9; text-align: left; border-bottom: 2px solid #D2D7D0;">
              <th style="padding: 10px; border: 1px solid #E1E5E0;">飯店</th>
              <th style="padding: 10px; border: 1px solid #E1E5E0;">姓名</th>
              <th style="padding: 10px; border: 1px solid #E1E5E0;">電話</th>
              <th style="padding: 10px; border: 1px solid #E1E5E0;">出發/航班</th>
              <th style="padding: 10px; border: 1px solid #E1E5E0;">起飛</th>
              <th style="padding: 10px; border: 1px solid #E1E5E0;">到達</th>
              <th style="padding: 10px; border: 1px solid #E1E5E0;">航班</th>
              <th style="padding: 10px; border: 1px solid #E1E5E0;">人數</th>
              <th style="padding: 10px; border: 1px solid #E1E5E0;">備註</th>
            </tr>
          </thead>
          <tbody>
    `;
    arrivals.forEach(row => {
      htmlBody += `
        <tr style="border-bottom: 1px solid #E1E5E0;">
          <td style="padding: 10px; border: 1px solid #E1E5E0; font-weight: bold; color: #4A6B5D;">${row.飯店 || ''}</td>
          <td style="padding: 10px; border: 1px solid #E1E5E0;">${row.姓名 || ''}</td>
          <td style="padding: 10px; border: 1px solid #E1E5E0; white-space: nowrap;">${row.電話 || ''}</td>
          <td style="padding: 10px; border: 1px solid #E1E5E0;">${row['班次/航班'] || ''}</td>
          <td style="padding: 10px; border: 1px solid #E1E5E0; text-align: center;">${row.起飛時間 || ''}</td>
          <td style="padding: 10px; border: 1px solid #E1E5E0; text-align: center; font-weight: bold; background-color: #FFF5F0; color: #D98A6C;">${row.送機時間 || ''}</td>
          <td style="padding: 10px; border: 1px solid #E1E5E0; text-align: center; font-weight: bold;">${row.航班 || ''}</td>
          <td style="padding: 10px; border: 1px solid #E1E5E0; text-align: center; font-weight: bold;">${row.人數 || ''}</td>
          <td style="padding: 10px; border: 1px solid #E1E5E0; color: #666; font-size: 12px;">${row.備註 || ''}</td>
        </tr>
      `;
    });
    htmlBody += `</tbody></table></div>`;
  }
  
  // --- 送機表格 ---
  htmlBody += `<h3 style="color: #D98A6C; border-left: 4px solid #D98A6C; padding-left: 10px; margin-top: 30px;">🛫 ${dateStr}送機清單 (${departures.length} 筆)</h3>`;
  if (departures.length === 0) {
    htmlBody += `<p style="color: #666; font-style: italic; padding: 10px;">無送機行程。</p>`;
  } else {
    htmlBody += `
      <div style="overflow-x: auto;">
        <table style="width: 100%; border-collapse: collapse; background-color: white; font-size: 13px; margin-bottom: 15px; border-radius: 4px; overflow: hidden; box-shadow: 0 1px 3px rgba(0,0,0,0.1);">
          <thead>
            <tr style="background-color: #FFF2ED; text-align: left; border-bottom: 2px solid #F6DDD4;">
              <th style="padding: 10px; border: 1px solid #F2E3DE;">飯店</th>
              <th style="padding: 10px; border: 1px solid #F2E3DE;">房號</th>
              <th style="padding: 10px; border: 1px solid #F2E3DE;">姓名</th>
              <th style="padding: 10px; border: 1px solid #F2E3DE;">電話</th>
              <th style="padding: 10px; border: 1px solid #F2E3DE;">起飛</th>
              <th style="padding: 10px; border: 1px solid #F2E3DE;">送機時間</th>
              <th style="padding: 10px; border: 1px solid #F2E3DE;">人數</th>
              <th style="padding: 10px; border: 1px solid #F2E3DE;">備註</th>
            </tr>
          </thead>
          <tbody>
    `;
    departures.forEach(row => {
      htmlBody += `
        <tr style="border-bottom: 1px solid #F2E3DE;">
          <td style="padding: 10px; border: 1px solid #F2E3DE; font-weight: bold; color: #4A6B5D;">${row.飯店 || ''}</td>
          <td style="padding: 10px; border: 1px solid #F2E3DE; font-weight: bold; text-align: center;">${row.房號 || ''}</td>
          <td style="padding: 10px; border: 1px solid #F2E3DE;">${row.姓名 || ''}</td>
          <td style="padding: 10px; border: 1px solid #F2E3DE; white-space: nowrap;">${row.電話 || ''}</td>
          <td style="padding: 10px; border: 1px solid #F2E3DE; text-align: center;">${row.起飛時間 || ''}</td>
          <td style="padding: 10px; border: 1px solid #F2E3DE; text-align: center; font-weight: bold; background-color: #FFF5F0; color: #D98A6C;">${row.送機時間 || ''}</td>
          <td style="padding: 10px; border: 1px solid #F2E3DE; text-align: center; font-weight: bold;">${row.人數 || ''}</td>
          <td style="padding: 10px; border: 1px solid #F2E3DE; color: #666; font-size: 12px;">${row.備註 || ''}</td>
        </tr>
      `;
    });
    htmlBody += `</tbody></table></div>`;
  }
  
  htmlBody += `
      <div style="margin-top: 30px; border-top: 1px solid #E1E5E0; padding-top: 15px; font-size: 12px; color: #888; text-align: center;">
        此郵件由自動發送。請勿直接回覆。
      </div>
    </div>
  `;
  
  // 發送電子郵件
  MailApp.sendEmail({
    to: targetEmail,
    subject: `【民宿接送機】${dateStr} `,
    htmlBody: htmlBody
  });
}

// ==========================================================================
// Google 日曆連動功能 (Google Calendar)
// ==========================================================================

/**
 * 取得目標 Google 日曆物件（若 CALENDAR_ID 留空則回傳預設主日曆）
 */
function getTargetCalendar() {
  if (CALENDAR_ID && CALENDAR_ID.trim() !== "") {
    const cal = CalendarApp.getCalendarById(CALENDAR_ID.trim());
    if (!cal) {
      throw new Error('找不到指定的日曆 ID：' + CALENDAR_ID);
    }
    return cal;
  }
  return CalendarApp.getDefaultCalendar();
}

/**
 * 將 Google CalendarEvent 物件格式化為前端使用的 JSON 結構
 */
function formatCalendarEvent(ev, timeZone) {
  const isAllDay = ev.isAllDayEvent();
  let startDateStr = "";
  let endDateStr = "";
  let startTimeStr = "";
  let endTimeStr = "";

  if (isAllDay) {
    const startObj = ev.getAllDayStartDate();
    const endObjExclusive = ev.getAllDayEndDate();
    // Google 全天行程的結束日期為「不含當天」(exclusive)，減去 1 天轉為實際最後一天
    let endObjInclusive = new Date(endObjExclusive.getTime() - 86400000);
    if (endObjInclusive < startObj) {
      endObjInclusive = startObj;
    }
    startDateStr = Utilities.formatDate(startObj, timeZone, "yyyy-MM-dd");
    endDateStr = Utilities.formatDate(endObjInclusive, timeZone, "yyyy-MM-dd");
  } else {
    const startObj = ev.getStartTime();
    const endObj = ev.getEndTime();
    startDateStr = Utilities.formatDate(startObj, timeZone, "yyyy-MM-dd");
    // 若結束時間剛好在隔日 00:00:00，歸屬於前一天避免多出現在隔日
    const endCheck = (endObj > startObj && Utilities.formatDate(endObj, timeZone, "HH:mm:ss") === "00:00:00")
      ? new Date(endObj.getTime() - 60000)
      : endObj;
    endDateStr = Utilities.formatDate(endCheck, timeZone, "yyyy-MM-dd");
    startTimeStr = Utilities.formatDate(startObj, timeZone, "HH:mm");
    endTimeStr = Utilities.formatDate(endObj, timeZone, "HH:mm");
  }

  return {
    id: ev.getId(),
    itemType: "event",
    title: ev.getTitle() || "(無標題)",
    date: startDateStr,
    endDate: endDateStr,
    startTime: startTimeStr,
    endTime: endTimeStr,
    isAllDay: isAllDay,
    location: ev.getLocation() || "",
    description: ev.getDescription() || ""
  };
}

/**
 * 讀取指定天數範圍內的 Google 日曆行程
 */
function getCalendarEventsRange(daysBefore, daysAfter, timeZone) {
  const cal = getTargetCalendar();
  const now = new Date();
  const start = new Date(now.getFullYear(), now.getMonth(), now.getDate() + daysBefore, 0, 0, 0);
  const end = new Date(now.getFullYear(), now.getMonth(), now.getDate() + daysAfter, 23, 59, 59);

  const events = cal.getEvents(start, end);
  return events.map(ev => formatCalendarEvent(ev, timeZone));
}

/**
 * 在 Google 日曆中新增行程
 */
function addCalendarEvent(eventData, timeZone) {
  if (!eventData || !eventData.date || !eventData.title) {
    throw new Error('缺少必要的日期或行程標題');
  }

  const cal = getTargetCalendar();
  const parts = String(eventData.date).split('-');
  const year = parseInt(parts[0], 10);
  const month = parseInt(parts[1], 10) - 1;
  const day = parseInt(parts[2], 10);

  const options = {};
  if (eventData.description) options.description = eventData.description;
  if (eventData.location) options.location = eventData.location;

  let createdEvent;
  if (!eventData.startTime) {
    // 未填寫時間 -> 建立全天行程
    const targetDate = new Date(year, month, day);
    createdEvent = cal.createAllDayEvent(eventData.title, targetDate, options);
  } else {
    const startParts = String(eventData.startTime).split(':');
    const startHour = parseInt(startParts[0], 10) || 0;
    const startMin = parseInt(startParts[1], 10) || 0;
    const startDateTime = new Date(year, month, day, startHour, startMin, 0);

    let endDateTime;
    if (eventData.endTime) {
      const endParts = String(eventData.endTime).split(':');
      const endHour = parseInt(endParts[0], 10) || startHour;
      const endMin = parseInt(endParts[1], 10) || startMin;
      endDateTime = new Date(year, month, day, endHour, endMin, 0);
      if (endDateTime <= startDateTime) {
        endDateTime = new Date(startDateTime.getTime() + 60 * 60 * 1000);
      }
    } else {
      // 未填結束時間預設為 1 小時
      endDateTime = new Date(startDateTime.getTime() + 60 * 60 * 1000);
    }

    createdEvent = cal.createEvent(eventData.title, startDateTime, endDateTime, options);
  }

  return formatCalendarEvent(createdEvent, timeZone);
}

/**
 * 刪除指定的 Google 日曆行程
 */
function deleteCalendarEvent(eventId, dateStr) {
  if (!eventId) throw new Error('缺少行程 ID');
  const cal = getTargetCalendar();

  // 優先在該日期前後查找（可正確刪除重複性行程的單次事件）
  if (dateStr) {
    const parts = String(dateStr).split('-');
    if (parts.length === 3) {
      const year = parseInt(parts[0], 10);
      const month = parseInt(parts[1], 10) - 1;
      const day = parseInt(parts[2], 10);
      const dayStart = new Date(year, month, day - 1, 0, 0, 0);
      const dayEnd = new Date(year, month, day + 1, 23, 59, 59);
      const events = cal.getEvents(dayStart, dayEnd);
      for (let i = 0; i < events.length; i++) {
        if (events[i].getId() === eventId) {
          events[i].deleteEvent();
          return;
        }
      }
    }
  }

  // 備用方式：直接以 ID 查找
  const ev = cal.getEventById(eventId);
  if (ev) {
    ev.deleteEvent();
    return;
  }

  throw new Error('找不到對應的行事曆行程');
}

// ==========================================================================
// Google 日曆「工作」連動功能 (Google Tasks API)
// 使用前需在 Apps Script 左側「服務 (+)」啟用「Tasks API」
// ==========================================================================

/**
 * 一次性測試並授權 Google 日曆與 Google Tasks 權限
 * （請在 Apps Script 編輯器上方選擇此函式並按「執行」完成授權）
 */
function testCalendarAndTasksAuth() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone();
  const cal = getTargetCalendar();
  Logger.log('已成功連線日曆：' + cal.getName());
  if (typeof Tasks === 'undefined') {
    throw new Error('尚未在左側「服務 (+)」加入「Tasks API」，請先加入後再執行一次。');
  }
  const lists = Tasks.Tasklists.list({ maxResults: 10 });
  const listItems = (lists && lists.items) ? lists.items : [];
  Logger.log('已成功連線 Google Tasks，共找到 ' + listItems.length + ' 個工作清單');
  const taskRes = getGoogleTasksRange(-30, 120, tz);
  Logger.log('共抓到有日期的工作：' + taskRes.tasks.length + ' 筆');
  taskRes.tasks.slice(0, 10).forEach(t => {
    Logger.log(' - [' + t.date + '] ' + t.title + ' (完成:' + t.completed + ')');
  });
}

/**
 * 讀取指定天數範圍內、有設定日期的 Google Tasks 工作項目
 */
function getGoogleTasksRange(daysBefore, daysAfter, timeZone) {
  if (typeof Tasks === 'undefined') {
    return { tasks: [], error: 'NOT_ENABLED' };
  }

  const now = new Date();
  const minDateObj = new Date(now.getFullYear(), now.getMonth(), now.getDate() + daysBefore);
  const maxDateObj = new Date(now.getFullYear(), now.getMonth(), now.getDate() + daysAfter);
  const minDateStr = Utilities.formatDate(minDateObj, timeZone, "yyyy-MM-dd");
  const maxDateStr = Utilities.formatDate(maxDateObj, timeZone, "yyyy-MM-dd");

  const taskListsResp = Tasks.Tasklists.list({ maxResults: 100 });
  const taskLists = (taskListsResp && taskListsResp.items) ? taskListsResp.items : [];
  const results = [];

  taskLists.forEach(list => {
    let pageToken = null;
    do {
      const opts = {
        showCompleted: true,
        showHidden: true,
        maxResults: 100
      };
      if (pageToken) opts.pageToken = pageToken;

      const resp = Tasks.Tasks.list(list.id, opts);
      const items = (resp && resp.items) ? resp.items : [];

      items.forEach(t => {
        if (t.deleted || !t.due) return;
        // Google Tasks 的 due 為 RFC 3339 (YYYY-MM-DDT00:00:00.000Z)，直接取前 10 碼最準確
        const dueDateStr = String(t.due).slice(0, 10);
        const isCompleted = t.status === "completed";
        // 未完成的工作不論逾期多久皆保留，已完成的工作則保留在指定日期範圍內
        if ((!isCompleted && dueDateStr <= maxDateStr) || (dueDateStr >= minDateStr && dueDateStr <= maxDateStr)) {
          results.push({
            id: t.id,
            itemType: "task",
            taskListId: list.id,
            taskListTitle: list.title || "",
            title: t.title || "(無標題工作)",
            date: dueDateStr,
            endDate: dueDateStr,
            startTime: "",
            endTime: "",
            isAllDay: true,
            completed: isCompleted,
            location: "",
            description: t.notes || ""
          });
        }
      });

      pageToken = resp ? resp.nextPageToken : null;
    } while (pageToken);
  });

  return { tasks: results, error: "" };
}

/**
 * 在 Google Tasks 預設清單中新增一筆有日期的工作
 */
function addGoogleTask(taskData) {
  if (typeof Tasks === 'undefined') {
    throw new Error('尚未啟用 Google Tasks API 服務');
  }
  if (!taskData || !taskData.date || !taskData.title) {
    throw new Error('缺少必要的日期或工作名稱');
  }

  const listsResp = Tasks.Tasklists.list({ maxResults: 1 });
  const defaultList = (listsResp && listsResp.items && listsResp.items.length > 0)
    ? listsResp.items[0]
    : { id: '@default', title: '' };

  const created = Tasks.Tasks.insert({
    title: taskData.title,
    due: String(taskData.date) + "T00:00:00.000Z",
    notes: taskData.description || ""
  }, defaultList.id);

  return {
    id: created.id,
    itemType: "task",
    taskListId: defaultList.id,
    taskListTitle: defaultList.title || "",
    title: created.title || taskData.title,
    date: created.due ? String(created.due).slice(0, 10) : String(taskData.date),
    endDate: created.due ? String(created.due).slice(0, 10) : String(taskData.date),
    startTime: "",
    endTime: "",
    isAllDay: true,
    completed: created.status === "completed",
    location: "",
    description: created.notes || ""
  };
}

/**
 * 切換 Google Tasks 工作完成狀態
 */
function toggleGoogleTask(taskListId, taskId, completed) {
  if (typeof Tasks === 'undefined') {
    throw new Error('尚未啟用 Google Tasks API 服務');
  }
  const listId = taskListId || '@default';
  const task = Tasks.Tasks.get(listId, taskId);
  if (!task) throw new Error('找不到指定的工作項目');

  if (completed) {
    task.status = "completed";
  } else {
    task.status = "needsAction";
    delete task.completed;
  }

  Tasks.Tasks.update(task, listId, taskId);
}

/**
 * 刪除指定的 Google Tasks 工作項目
 */
function deleteGoogleTask(taskListId, taskId) {
  if (typeof Tasks === 'undefined') {
    throw new Error('尚未啟用 Google Tasks API 服務');
  }
  const listId = taskListId || '@default';
  Tasks.Tasks.remove(listId, taskId);
}

// ==========================================================================
// 每月／每週固定事項 -> 自動同步至 Google 日曆 (Google Tasks)
// ==========================================================================

const DEFAULT_RECURRING_RULES = [
  { ID: "rec_1", 週期類型: "每月最後一天", 日期值: "", 事項名稱: "核對豐運動乳清", 備註: "" },
  { ID: "rec_2", 週期類型: "每月最後一天", 日期值: "", 事項名稱: "民宿月結帳", 備註: "" },
  { ID: "rec_3", 週期類型: "每月固定日", 日期值: "1", 事項名稱: "印申請補助的卡", 備註: "" },
  { ID: "rec_4", 週期類型: "每月固定日", 日期值: "1", 事項名稱: "核薪-勁健", 備註: "" },
  { ID: "rec_5", 週期類型: "每月固定日", 日期值: "1", 事項名稱: "算薪水", 備註: "" },
  { ID: "rec_6", 週期類型: "每月固定日", 日期值: "21", 事項名稱: "勞健保查核", 備註: "" }
];

/**
 * 確保「固定排程」工作表存在（若無則自動建立並填入預設項目），並回傳所有規則
 */
function ensureRecurringSheet(ss) {
  let sheet = ss.getSheetByName('固定排程');
  if (!sheet) {
    sheet = ss.insertSheet('固定排程');
    sheet.appendRow(['ID', '週期類型', '日期值', '事項名稱', '備註']);
    DEFAULT_RECURRING_RULES.forEach(r => {
      sheet.appendRow([r.ID, r.週期類型, r.日期值, r.事項名稱, r.備註]);
    });
  }
  return getSheetData(sheet, false);
}

/**
 * 計算單一固定規則在「今天 ~ 未來 daysAhead 天」內應出現的所有日期 (YYYY-MM-DD)
 */
function getRecurringDatesForRule(rule, timeZone, daysAhead) {
  const ahead = daysAhead || 65;
  const now = new Date();
  const todayObj = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const endObj = new Date(now.getFullYear(), now.getMonth(), now.getDate() + ahead);
  const todayStr = Utilities.formatDate(todayObj, timeZone, "yyyy-MM-dd");
  const endStr = Utilities.formatDate(endObj, timeZone, "yyyy-MM-dd");

  const dates = [];
  const type = String(rule.週期類型 || "").trim();

  if (type === "每月最後一天") {
    for (let mOffset = 0; mOffset <= 3; mOffset++) {
      const lastDay = new Date(todayObj.getFullYear(), todayObj.getMonth() + mOffset + 1, 0);
      const dStr = Utilities.formatDate(lastDay, timeZone, "yyyy-MM-dd");
      if (dStr >= todayStr && dStr <= endStr && dates.indexOf(dStr) === -1) {
        dates.push(dStr);
      }
    }
  } else if (type === "每月固定日") {
    const targetDay = parseInt(rule.日期值, 10);
    if (!isNaN(targetDay) && targetDay >= 1 && targetDay <= 31) {
      for (let mOffset = 0; mOffset <= 3; mOffset++) {
        const y = todayObj.getFullYear();
        const m = todayObj.getMonth() + mOffset;
        const lastDayNum = new Date(y, m + 1, 0).getDate();
        const actualDay = Math.min(targetDay, lastDayNum);
        const dObj = new Date(y, m, actualDay);
        const dStr = Utilities.formatDate(dObj, timeZone, "yyyy-MM-dd");
        if (dStr >= todayStr && dStr <= endStr && dates.indexOf(dStr) === -1) {
          dates.push(dStr);
        }
      }
    }
  } else if (type === "每週固定日") {
    const targetWeekday = parseInt(rule.日期值, 10); // 0=日, 1=一 ... 6=六
    if (!isNaN(targetWeekday) && targetWeekday >= 0 && targetWeekday <= 6) {
      for (let dOffset = 0; dOffset <= ahead; dOffset++) {
        const dObj = new Date(todayObj.getFullYear(), todayObj.getMonth(), todayObj.getDate() + dOffset);
        if (dObj.getDay() === targetWeekday) {
          dates.push(Utilities.formatDate(dObj, timeZone, "yyyy-MM-dd"));
        }
      }
    }
  }

  return dates;
}

/**
 * 將固定排程規則中「未來 65 天內尚未建立」的工作自動同步寫入 Google 日曆 (Google Tasks)
 * 若該日期＋標題已存在（不論已完成或未完成），則跳過，絕不重複建立
 */
function syncRecurringRulesToTasks(rules, existingTasks, timeZone) {
  if (typeof Tasks === 'undefined' || !rules || rules.length === 0) return;

  let defaultList = null;

  rules.forEach(rule => {
    const title = String(rule.事項名稱 || "").trim();
    if (!title) return;

    const targetDates = getRecurringDatesForRule(rule, timeZone, 65);
    targetDates.forEach(dateStr => {
      const alreadyExists = existingTasks.some(t =>
        t.date === dateStr && String(t.title || "").trim() === title
      );
      if (alreadyExists) return;

      // 延遲查詢預設工作清單（只在真的需要寫入新工作時才呼叫 API）
      if (!defaultList) {
        const listsResp = Tasks.Tasklists.list({ maxResults: 1 });
        defaultList = (listsResp && listsResp.items && listsResp.items.length > 0)
          ? listsResp.items[0]
          : { id: '@default', title: '' };
      }

      const created = Tasks.Tasks.insert({
        title: title,
        due: dateStr + "T00:00:00.000Z",
        notes: rule.備註 ? String(rule.備註) : ""
      }, defaultList.id);

      existingTasks.push({
        id: created.id,
        itemType: "task",
        taskListId: defaultList.id,
        taskListTitle: defaultList.title || "",
        title: created.title || title,
        date: created.due ? String(created.due).slice(0, 10) : dateStr,
        endDate: created.due ? String(created.due).slice(0, 10) : dateStr,
        startTime: "",
        endTime: "",
        isAllDay: true,
        completed: created.status === "completed",
        location: "",
        description: created.notes || ""
      });
    });
  });
}

/**
 * 清理某條舊規則在「今天含以後」且「尚未完成」的對應 Google Tasks（供修改或刪除規則時使用）
 */
function removeFuturePendingTasksForRule(rule, existingTasks, timeZone) {
  if (typeof Tasks === 'undefined' || !rule) return;
  const oldTitle = String(rule.事項名稱 || "").trim();
  if (!oldTitle) return;

  const targetDates = getRecurringDatesForRule(rule, timeZone, 65);
  if (targetDates.length === 0) return;

  for (let i = existingTasks.length - 1; i >= 0; i--) {
    const t = existingTasks[i];
    if (!t.completed && String(t.title || "").trim() === oldTitle && targetDates.indexOf(t.date) !== -1) {
      try {
        Tasks.Tasks.remove(t.taskListId || '@default', t.id);
        existingTasks.splice(i, 1);
      } catch (err) {
        Logger.log('清理舊固定工作失敗: ' + err.toString());
      }
    }
  }
}

/**
 * 新增或修改固定排程規則，並立即同步更新 Google 日曆 (Google Tasks)
 */
function saveRecurringRuleAndSync(ss, ruleData, oldRule) {
  const timeZone = ss.getSpreadsheetTimeZone();
  ensureRecurringSheet(ss);
  saveRow('固定排程', ruleData, 'ID');

  const recurringRules = getSheetData(ss.getSheetByName('固定排程'), false);
  let googleTasks = [];

  if (typeof Tasks !== 'undefined') {
    const taskRes = getGoogleTasksRange(-30, 120, timeZone);
    googleTasks = taskRes.tasks || [];
    if (oldRule) {
      removeFuturePendingTasksForRule(oldRule, googleTasks, timeZone);
    }
    syncRecurringRulesToTasks(recurringRules, googleTasks, timeZone);
  }

  return {
    recurringRules: recurringRules,
    googleTasks: googleTasks
  };
}

/**
 * 刪除固定排程規則，並同步移除未來尚未完成的對應 Google Tasks
 */
function deleteRecurringRuleAndSync(ss, ruleId, oldRule) {
  const timeZone = ss.getSpreadsheetTimeZone();
  ensureRecurringSheet(ss);
  deleteRow('固定排程', ruleId, 'ID');

  const recurringRules = getSheetData(ss.getSheetByName('固定排程'), false);
  let googleTasks = [];

  if (typeof Tasks !== 'undefined') {
    const taskRes = getGoogleTasksRange(-30, 120, timeZone);
    googleTasks = taskRes.tasks || [];
    if (oldRule) {
      removeFuturePendingTasksForRule(oldRule, googleTasks, timeZone);
    }
  }

  return {
    recurringRules: recurringRules,
    googleTasks: googleTasks
  };
}
