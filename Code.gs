/**
 * 漂流瓶 - Google Apps Script 後端
 *
 * 部署方式：
 * 1. 開啟你的 Google 試算表
 * 2. 擴充功能 -> Apps Script
 * 3. 把這個檔案的內容全部貼上去（取代預設的 Code.gs 內容），存檔
 * 4. 把下面 SHEET_NAME 改成你試算表分頁（下方分頁標籤）的實際名稱
 * 5. 部署 -> 新增部署作業 -> 選擇類型「網頁應用程式」
 *    - 執行身分：我
 *    - 具有存取權的使用者：所有人
 * 6. 複製「網頁應用程式網址」，貼到前端 config.js 的 APPS_SCRIPT_URL
 *
 * 注意：之後如果修改了這份程式碼，要到「管理部署作業」->
 * 編輯（鉛筆圖示）-> 版本選「新版本」-> 部署，網址才會套用新程式碼。
 */

const SHEET_NAME = '工作表1'; // 請改成你試算表分頁的實際名稱
const CATCH_TIMEOUT_MINUTES = 30; // 撈起後超過這個時間沒回覆，會重新釋出讓別人撈

// 欄位順序（第一列請填入對應標題）
const COL = {
  TIME: 1,      // A：投遞時間
  QUESTION: 2,  // B：問題
  ANSWER: 3,    // C：回覆
  STATUS: 4,    // D：狀態（空白 / 已捕撈 / 已回覆）
  CAUGHT_AT: 5  // E：捕撈時間
};

function doGet(e) {
  const action = e.parameter.action;
  try {
    if (action === 'catch') return respond(catchQuestion());
    if (action === 'list') return respond(listAnswered());
    return respond({ error: '未知的 action：' + action });
  } catch (err) {
    return respond({ error: err.message });
  }
}

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    if (data.action === 'submit') return respond(submitQuestion(data.question));
    if (data.action === 'answer') return respond(submitAnswer(data.row, data.answer));
    return respond({ error: '未知的 action：' + data.action });
  } catch (err) {
    return respond({ error: err.message });
  }
}

function getSheet() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error('找不到分頁「' + SHEET_NAME + '」，請確認 SHEET_NAME 設定是否正確');
  return sheet;
}

// 投遞問題：在最下面新增一列
function submitQuestion(question) {
  question = (question || '').toString().trim();
  if (!question) return { error: '問題不能是空的' };
  if (question.length > 500) return { error: '問題太長了，請控制在 500 字以內' };

  const sheet = getSheet();
  sheet.appendRow([new Date(), question, '', '', '']);
  return { success: true };
}

// 捕撈：隨機挑一則還沒被認領（或認領已逾時）的問題，並立刻標記避免被別人重複撈到
function catchQuestion() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheet();
    const values = sheet.getDataRange().getValues();
    const now = new Date();
    const available = [];

    for (let i = 1; i < values.length; i++) {
      const question = values[i][COL.QUESTION - 1];
      if (!question) continue;
      const status = values[i][COL.STATUS - 1];
      const caughtAt = values[i][COL.CAUGHT_AT - 1];
      const isFree = !status ||
        (status === '已捕撈' && caughtAt && (now - new Date(caughtAt)) > CATCH_TIMEOUT_MINUTES * 60 * 1000);
      if (isFree) available.push(i + 1); // 試算表列號從 1 開始，第 1 列是標題
    }

    if (available.length === 0) return { empty: true };

    const rowIndex = available[Math.floor(Math.random() * available.length)];
    sheet.getRange(rowIndex, COL.STATUS).setValue('已捕撈');
    sheet.getRange(rowIndex, COL.CAUGHT_AT).setValue(now);

    const question = sheet.getRange(rowIndex, COL.QUESTION).getValue();
    return { row: rowIndex, question: question };
  } finally {
    lock.releaseLock();
  }
}

// 回信：把回覆寫回指定的列
function submitAnswer(row, answer) {
  answer = (answer || '').toString().trim();
  if (!row) return { error: '缺少列編號' };
  if (!answer) return { error: '回覆不能是空的' };
  if (answer.length > 1000) return { error: '回覆太長了，請控制在 1000 字以內' };

  const sheet = getSheet();
  const currentStatus = sheet.getRange(row, COL.STATUS).getValue();
  if (currentStatus === '已回覆') return { error: '這則問題已經被別人回覆過了' };

  sheet.getRange(row, COL.ANSWER).setValue(answer);
  sheet.getRange(row, COL.STATUS).setValue('已回覆');
  return { success: true };
}

// 已回覆清單，給 wall.html 用
function listAnswered() {
  const sheet = getSheet();
  const values = sheet.getDataRange().getValues();
  const list = [];
  for (let i = 1; i < values.length; i++) {
    if (values[i][COL.STATUS - 1] === '已回覆') {
      list.push({
        question: values[i][COL.QUESTION - 1],
        answer: values[i][COL.ANSWER - 1]
      });
    }
  }
  return { list: list.reverse() }; // 新的排前面
}

function respond(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
