/**
 * Google Sheets Apps Script.
 *
 * Usage:
 * 1. Convert the original .xlsx to a native Google Sheet first if needed.
 * 2. Paste this file into Extensions > Apps Script.
 * 3. Run setupPCAInputSheet once.
 * 4. Fill the "新增紀錄" sheet.
 * 5. Run addPCARecord, or assign addPCARecord to a drawing button.
 */

const PCA_CONFIG = {
  targetSheetId: 785276449,
  inputSheetName: '新增紀錄',
  recordStartRow: 22,
  headerRow: 1
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('PCA 紀錄')
    .addItem('建立/更新輸入區', 'setupPCAInputSheet')
    .addItem('新增紀錄到下方', 'addPCARecord')
    .addToUi();
}

function setupPCAInputSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet = getOrCreateInputSheet_(ss);

  inputSheet.clear();
  inputSheet.setColumnWidths(1, 1, 190);
  inputSheet.setColumnWidths(2, 1, 360);
  inputSheet.setColumnWidths(3, 1, 140);

  inputSheet.getRange('A1:C1')
    .merge()
    .setValue('術後止痛新增紀錄')
    .setFontWeight('bold')
    .setFontSize(16)
    .setBackground('#d9ead3');

  const fields = buildInputFields_();
  const values = fields.map(function(field) {
    return [field.label, '', field.note || ''];
  });

  inputSheet.getRange(2, 1, values.length, 3).setValues(values);
  inputSheet.getRange(2, 1, values.length, 1).setFontWeight('bold').setBackground('#f3f6f4');
  inputSheet.getRange(2, 2, values.length, 1).setBackground('#fffef2');
  inputSheet.getRange(2, 3, values.length, 1).setFontColor('#666666');

  fields.forEach(function(field, index) {
    const cell = inputSheet.getRange(index + 2, 2);
    if (field.type === 'date') {
      cell.setNumberFormat('yyyy/mm/dd');
    }
    if (field.type === 'datetime') {
      cell.setNumberFormat('yyyy/mm/dd hh:mm');
    }
    if (field.choices) {
      cell.setDataValidation(
        SpreadsheetApp.newDataValidation()
          .requireValueInList(field.choices, true)
          .setAllowInvalid(false)
          .build()
      );
    }
  });

  inputSheet.getRange(values.length + 4, 1, 1, 3)
    .merge()
    .setValue('填完後，用上方選單「PCA 紀錄 > 新增紀錄到下方」，或插入繪圖按鈕並指定指令碼 addPCARecord。')
    .setBackground('#cfe2f3')
    .setFontWeight('bold');

  inputSheet.setFrozenRows(1);
  ss.setActiveSheet(inputSheet);
}

function addPCARecord() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const targetSheet = getTargetSheet_(ss);
  const inputSheet = ss.getSheetByName(PCA_CONFIG.inputSheetName);

  if (!inputSheet) {
    throw new Error('找不到「新增紀錄」工作表，請先執行 setupPCAInputSheet。');
  }

  const fields = buildInputFields_();
  const inputValues = inputSheet.getRange(2, 2, fields.length, 1).getValues().flat();
  const headerMap = getHeaderMap_(targetSheet);
  const row = new Array(targetSheet.getLastColumn()).fill('');

  fields.forEach(function(field, index) {
    if (!field.header) {
      return;
    }
    const column = headerMap[field.header];
    if (column) {
      row[column - 1] = inputValues[index];
    }
  });

  validateRequired_(fields, inputValues);

  const appendRow = findAppendRow_(targetSheet, headerMap);
  targetSheet.getRange(appendRow, 1, 1, row.length).setValues([row]);

  clearInputValues_(inputSheet, fields.length);
  ss.toast('已新增到第 ' + appendRow + ' 列。', 'PCA 紀錄', 5);
}

function buildInputFields_() {
  const sideEffects = [
    '0 = none',
    'V = vomiting & nausea',
    'P = pruritus',
    'N = Nightmare',
    'M = limbs numbness',
    'U = urine retention',
    'D = dizziness',
    'S = skin rash',
    'F = 假日未評估',
    'E = 機器已收回或出院',
    'L = 病患鎮定安眠',
    'OP = 手術中未遇',
    '其他'
  ];

  const fields = [
    { label: '日期', header: '日期', type: 'date', required: true },
    { label: '年紀', header: '年紀', choices: numberChoices_(0, 120), required: true },
    { label: '性別', header: '性別', choices: ['1. 男', '2. 女', '1', '2'], required: true },
    { label: '病歷號', header: '病歷號', required: true },
    { label: '科別', header: '科別', choices: ['CS', 'CVS', 'GS', 'GU', 'GYN', 'OBS', 'ORTH', '其他'], required: true },
    { label: '手術部位', header: '手術部位', choices: ['1. 胸部', '2. 腹部', '3. 下肢', '4. 胸腹部', '5. 其它', '6. 背部', '1', '2', '3', '4', '5', '6'], required: true },
    { label: '主治醫師', header: '主治醫師', choices: ['1. 姜翰良', '2. 何牧', '3. 溫淮緯', '4. 蔡蕙憶', '5. 林毓祺', '6. 其他', '1', '2', '3', '4', '5', '6'] },
    { label: '住院醫師', header: '住院醫師' },
    { label: '方法', header: '方法', choices: ['1. PCIA', '2. PCEA', '3. Intrathecal Morphine', '4. Nerve block', '1', '2', '3', '4'], required: true },
    { label: 'OPIOIDS - Morphine', header: 'OPIOIDS', choices: ['未使用', '0.2', '0.3', '100', '其他'] },
    { label: 'OPIOIDS - Fentanyl', header: 'Unnamed: 10', choices: ['未使用', '6', '14', '20', '其他'] },
    { label: 'LOCAL - 1% Ropivacaine', header: 'LOCAL', choices: ['未使用', '使用', '5ml', '10ml', '20ml', '40ml', '其他'] },
    { label: 'LOCAL - 0.5% marcaine', header: 'LOCAL.1', choices: ['未使用', '使用', '其他'] },
    { label: 'ANESTHESICS', header: 'ANESTHESICS', choices: ['未使用', 'N/S 226ml', 'N/S 241ml', 'N/S 400ml', '2% Lidocaine', '其他'] },
    { label: 'NMDA blocker', header: 'NMDA blocker', choices: ['未使用', 'Ketamine 5mg', '其他'] },
    { label: 'a2-blocker', header: 'a2-blocker', choices: ['未使用', 'Epinephrine 0.1ml', 'Epinephrine 0.2ml', '其他'] },
    { label: 'Antiemetic', header: 'Antiemetic', choices: ['未使用', 'Droperidol 5mg', '其他'] }
  ];

  [
    ['術後當天', '術後當天', 'Unnamed: 18', 'Unnamed: 19', 'Unnamed: 20'],
    ['術後第一天', '  術 後 第 一 天', 'Unnamed: 22', 'Unnamed: 23', 'Unnamed: 24'],
    ['術後第二天', '  術 後 第 二 天', 'Unnamed: 26', 'Unnamed: 27', 'Unnamed: 28'],
    ['術後第三天', '  術 後 第 三 天', 'Unnamed: 30', 'Unnamed: 31', 'Unnamed: 32'],
    ['術後第四天', '   術 後 第 四 天', 'Unnamed: 34', 'Unnamed: 35', 'Unnamed: 36'],
    ['術後第五天', '  術 後 第 五 天', 'Unnamed: 38', 'Unnamed: 39', 'Unnamed: 40'],
    ['術後第六天', '  術 後 第 六 天', 'Unnamed: 42', 'Unnamed: 43', 'Unnamed: 44']
  ].forEach(function(day) {
    fields.push({ label: day[0] + ' VAPS（咳嗽時）', header: day[1], choices: vapsChoices_() });
    fields.push({ label: day[0] + ' VAPS（休息時）', header: day[2], choices: vapsChoices_() });
    fields.push({ label: day[0] + ' Side effect', header: day[3], choices: sideEffects });
    fields.push({ label: day[0] + ' Total dose', header: day[4] });
  });

  fields.push(
    { label: '滿意度', header: '滿意度', choices: numberChoices_(0, 10) },
    { label: '住院期間有無副作用', header: '住院期間有無副作用', choices: ['0 = none', '1 = yes', '0', '1'] },
    { label: '拔除 PCEA 日期、時間', header: '拔除PCEA日期、時間', type: 'datetime' },
    { label: '移除者', header: '移除者' },
    { label: '備註', header: '備註' },
    { label: '金額', header: '金額' }
  );

  return fields;
}

function getTargetSheet_(ss) {
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    if (sheets[i].getSheetId() === PCA_CONFIG.targetSheetId) {
      return sheets[i];
    }
  }
  throw new Error('找不到 gid=' + PCA_CONFIG.targetSheetId + ' 的工作表。請確認網址中的 gid 是否正確。');
}

function getOrCreateInputSheet_(ss) {
  return ss.getSheetByName(PCA_CONFIG.inputSheetName) || ss.insertSheet(PCA_CONFIG.inputSheetName, 0);
}

function getHeaderMap_(sheet) {
  const headers = sheet.getRange(PCA_CONFIG.headerRow, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
  const map = {};
  headers.forEach(function(header, index) {
    if (header && !map[header]) {
      map[header] = index + 1;
    }
  });
  return map;
}

function findAppendRow_(sheet, headerMap) {
  const dateColumn = headerMap['日期'] || 1;
  const chartColumn = headerMap['病歷號'] || 4;
  const lastRow = Math.max(sheet.getLastRow(), PCA_CONFIG.recordStartRow);
  const rowCount = lastRow - PCA_CONFIG.recordStartRow + 1;
  const dateValues = sheet.getRange(PCA_CONFIG.recordStartRow, dateColumn, rowCount, 1).getDisplayValues();
  const chartValues = sheet.getRange(PCA_CONFIG.recordStartRow, chartColumn, rowCount, 1).getDisplayValues();

  let lastDataRow = PCA_CONFIG.recordStartRow - 1;
  for (let i = 0; i < rowCount; i++) {
    if (dateValues[i][0] || chartValues[i][0]) {
      lastDataRow = PCA_CONFIG.recordStartRow + i;
    }
  }
  return lastDataRow + 1;
}

function validateRequired_(fields, values) {
  const missing = [];
  fields.forEach(function(field, index) {
    if (field.required && values[index] === '') {
      missing.push(field.label);
    }
  });
  if (missing.length) {
    throw new Error('以下欄位尚未填寫：' + missing.join('、'));
  }
}

function clearInputValues_(inputSheet, fieldCount) {
  inputSheet.getRange(2, 2, fieldCount, 1).clearContent();
}

function numberChoices_(start, end) {
  const choices = [];
  for (let i = start; i <= end; i++) {
    choices.push(String(i));
  }
  return choices;
}

function vapsChoices_() {
  return ['無法評估'].concat(numberChoices_(0, 10));
}
