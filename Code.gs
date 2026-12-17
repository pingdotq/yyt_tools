// ==================== 全局设置 ====================
const LOCK_CELL = 'Q1'; // 用于锁定的单元格
const LOCK_TIMEOUT_MINUTES = 3; // 锁的超时时间（分钟）

/**
 * Legacy Web App URL: the user interface is now hosted by Cloudflare Pages.
 */
function doGet() {
  return jsonResponse({ success: false, message: '请从 Cloudflare Pages 页面使用此服务。' });
}

/**
 * Pages Functions 后端 API。API 密钥存放在 Apps Script 项目属性中，
 * 浏览器只访问 Pages，不会得到该密钥。
 */
function doPost(e) {
  try {
    const request = JSON.parse(e.postData.contents);
    const expectedKey = PropertiesService.getScriptProperties().getProperty('CLOUDFLARE_API_KEY');
    if (!expectedKey || request.apiKey !== expectedKey) {
      return jsonResponse({ success: false, message: '未授权的请求。' });
    }

    let result;
    switch (request.action) {
      case 'requestSessionLockAndSerial':
        result = requestSessionLockAndSerial(request.sheetName);
        break;
      case 'releaseSessionLock':
        releaseSessionLock(request.sheetName);
        result = { success: true };
        break;
      case 'processMultipleTrackingNumbers':
        result = processMultipleTrackingNumbers(request.entries, request.sheetName);
        break;
      case 'getSheetData':
        result = getSheetData(request.sheetName, request.rowCount);
        break;
      default:
        result = { success: false, message: '未知的 API 操作。' };
    }
    return jsonResponse(result);
  } catch (error) {
    Logger.log(error);
    return jsonResponse({ success: false, message: '服务器处理请求时发生错误。' });
  }
}

function jsonResponse(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function getEntrySheet(sheetName) {
  if (sheetName !== '总表' && sheetName !== '重发录入') {
    throw new Error('无效的录入工作表。');
  }
  return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
}

/**
 * 请求所选工作表的会话锁并获取初始序号。
 * @returns {object} 返回成功与否、消息以及最新的序号
 */
function requestSessionLockAndSerial(sheetName = '总表') {
  const sheet = getEntrySheet(sheetName);
  if (!sheet) {
    return { success: false, message: `错误：找不到名为“${sheetName}”的工作表。` };
  }
  
  const lockRange = sheet.getRange(LOCK_CELL);
  const lockTimestamp = lockRange.getValue();
  const currentTime = new Date().getTime();

  // 检查是否存在有效的锁
  if (lockTimestamp && typeof lockTimestamp.getTime === 'function') {
    const timeElapsed = (currentTime - lockTimestamp.getTime()) / 1000 / 60;

    // 如果锁未超时，则拒绝新的请求
    if (timeElapsed < LOCK_TIMEOUT_MINUTES) {
      const waitTime = Math.ceil(LOCK_TIMEOUT_MINUTES - timeElapsed);
      return { success: false, message: `系统当前正被占用，请大约 ${waitTime} 分钟后再试。` };
    }
  }

  // 授予锁 (写入新的时间戳) 或 强制解锁 (覆盖旧的时间戳)
  lockRange.setValue(new Date(currentTime));
  
  // 返回最新的序号
  const lastSerial = sheet.getRange('C2').getValue() || '0a';
  return { success: true, serial: lastSerial };
}

/**
 * 释放会话锁（由前端在关闭页面时尝试调用）
 */
function releaseSessionLock(sheetName = '总表') {
  try {
    const sheet = getEntrySheet(sheetName);
    if (sheet) {
      sheet.getRange(LOCK_CELL).clearContent();
    }
  } catch (e) {
    // 忽略错误，因为这是一个尽力而为的操作
  }
}

/**
 * 接收前端生成的完整数据（包括序号）并写入表格
 * @param {Array<Object>} entries - 包含 {tracking, serial} 对象的数组
 * @param {string} sheetName - 要写入的工作表名称
 * @returns {object} 返回操作结果
 */
function processMultipleTrackingNumbers(entries, sheetName = '总表') {
  if (!entries || !Array.isArray(entries) || entries.length === 0) {
    return { success: false, message: "提交的数据为空。" };
  }

  const sheet = getEntrySheet(sheetName);
  if (!sheet) {
    return { success: false, message: `找不到名为“${sheetName}”的工作表。` };
  }
  
  try {
    const numToInsert = entries.length;
    const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    
    // 直接使用前端传来的数据（单号和序号）
    const dataToWrite = entries.map(entry => [today, entry.tracking, entry.serial]);
    
    // 反转数组，确保最后录入的在最上面
    const reversedData = dataToWrite.reverse();

    // 批量插入行和写入数据
    sheet.insertRows(2, numToInsert);
    sheet.getRange(2, 1, numToInsert, 3).setValues(reversedData);
    
    // 成功提交后，释放锁
    sheet.getRange(LOCK_CELL).clearContent();

    return { success: true, message: `✅ 成功写入 ${numToInsert} 个单号！会话已结束。` };

  } catch (e) {
    Logger.log(e);
    return { success: false, message: "处理过程中发生意外错误: " + e.message };
  }
}

// ============== 您原有的其他函数（已恢复） ==============

/**
 * [已恢复] 根据 Tracking Number 搜索信息
 */
function searchTrackingNumber(trackingNumber) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("总表");
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    const rowValue = (data[i][1] || "").toString().toUpperCase();
    if (rowValue === trackingNumber.toString().toUpperCase()) {
      const seq = data[i][2];
      const operation = data[i][3] || "后台还未处理";
      const description = data[i][4] || "";
      return {
        tracking: trackingNumber,
        seq,
        operation,
        description
      };
    }
  }

  return {
    tracking: trackingNumber,
    operation: "未找到",
    description: "此 Tracking Number 不存在"
  };
}

/**
 * 从指定的工作表中获取 B 列到 E 列的指定行数的数据。
 * @param {string} sheetName 工作表名称 (例如 "总表")
 ** @param {number} rowCount 要获取的行数 (例如 100)
 * @returns {Array<Array<string>>} 返回二维数组数据
 */
function getSheetData(sheetName, rowCount) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);
    
    if (!sheet) {
      throw new Error(`未找到工作表: ${sheetName}`);
    }
    
    const rowsToGet = parseInt(rowCount, 10);
    if (isNaN(rowsToGet) || rowsToGet <= 0) {
      throw new Error("无效的行数。");
    }

    // *** 修改 ***
    // getRange(起始行, 起始列, 行数, 列数)
    // 起始列 2 = B列, 列数 4 = B,C,D,E 共4列
    const range = sheet.getRange(1, 2, rowsToGet, 4); 
    const values = range.getValues();
    
    return values;
    
  } catch (e) {
    Logger.log(e);
    throw new Error(`服务器错误: ${e.message}`);
  }
}


/**
 * [已恢复] 简单的 onEdit 触发器
 */
function onEdit(e) {
  const range = e.range;
  const sheet = range.getSheet();

  if (sheet.getName() != "总表" && sheet.getName() != "重发录入") return;

  const row = range.getRow();

  switch (range.getColumn()) {
    case 4:
      insertDateToColumn(sheet, row, 6);
      break;
    case 8:
      insertDateToColumn(sheet, row, 9);
      break;
    case 12:
      insertDateToColumn(sheet, row, 13);
      break;
    default:
      return;
  }
}

/**
 * [已恢复] 清空特定工作表内容的函数
 */
function clearContent() {
  const sheetName  = "换单结果";
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  if(!sheet) {
    return;
  }
  sheet.clearContents();
}

/**
 * [已恢复] 插入日期的辅助函数
 */
function insertDateToColumn(sheet, row, col) {
  const cell = sheet.getRange(row, col);
  if (!cell.getValue()) {
    const date = new Date();
    cell.setValue(date);
  }
}

/**
 * [已恢复] 36进制递增的辅助函数 (虽然当前逻辑未使用，但为您保留)
 */
function incrementBase36(base36String) {
  const decimalValue = parseInt(base36String, 36);
  const incrementedDecimal = isNaN(decimalValue) ? 1 : decimalValue + 1;
  return incrementedDecimal.toString(36).toUpperCase();
}

/**
 * [已恢复] 生成下一个序号的函数
 */
function generateNextSerial(lastSerial) {
  const match = lastSerial.match(/^(\d+)([a-z])$/i);
  if (!match) return '0a';

  let number = parseInt(match[1], 10);
  let letter = match[2].toLowerCase();

  number += 1;

  if (number > 99) {
    number = 0;
    letter = String.fromCharCode(letter.charCodeAt(0) + 1);
    if (letter > 'z') {
      letter = 'a';
    }
  }
  return `${number}${letter}`;
}