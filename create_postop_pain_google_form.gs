/**
 * Creates a Google Form for postoperative pain records and sends responses to
 * a response spreadsheet owned by the Google account that runs this script.
 */
function createPostopPainGoogleForm() {
  const formTitle = '屏榮2024年術後止痛個案紀錄表';
  const responseSheetTitle = '屏榮2024年術後止痛個案紀錄表 回覆';

  const form = FormApp.create(formTitle)
    .setDescription('由原始術後止痛統計資料轉換。每位個案填寫一次。')
    .setCollectEmail(false)
    .setAllowResponseEdits(true)
    .setProgressBar(true);

  const responseSheet = SpreadsheetApp.create(responseSheetTitle);
  form.setDestination(FormApp.DestinationType.SPREADSHEET, responseSheet.getId());

  addPatientSection_(form);
  addMedicationSection_(form);
  addPainDailySection_(form);
  addOutcomeSection_(form);

  Logger.log('Form edit URL: ' + form.getEditUrl());
  Logger.log('Form public URL: ' + form.getPublishedUrl());
  Logger.log('Response sheet URL: ' + responseSheet.getUrl());

  return {
    formEditUrl: form.getEditUrl(),
    formPublicUrl: form.getPublishedUrl(),
    responseSheetUrl: responseSheet.getUrl()
  };
}

function addPatientSection_(form) {
  form.addPageBreakItem().setTitle('基本資料');

  form.addDateItem().setTitle('日期').setRequired(true);
  form.addListItem().setTitle('年紀').setChoiceValues(numberChoices_(0, 120)).setRequired(true);
  form.addListItem().setTitle('性別').setChoiceValues(['1. 男', '2. 女']).setRequired(true);
  form.addTextItem().setTitle('病歷號').setRequired(true);

  form.addListItem().setTitle('科別').setChoiceValues([
    'ANES', 'CS', 'CVS', 'ENT', 'GS', 'GU', 'GYN', 'NS', 'OBS', 'ORTH', 'PRS',
    'URO', '其他'
  ]).setRequired(true);

  form.addListItem().setTitle('手術部位').setChoiceValues([
    '1. 胸部',
    '2. 腹部',
    '3. 下肢',
    '4. 胸腹部',
    '5. 其它',
    '6. 背部'
  ]).setRequired(true);

  form.addListItem().setTitle('主治醫師').setChoiceValues([
    '1. 姜翰良',
    '2. 何牧',
    '3. 溫淮緯',
    '4. 蔡蕙憶',
    '5. 林毓祺',
    '6. 其他'
  ]).setRequired(false);

  form.addTextItem().setTitle('住院醫師').setRequired(false);

  form.addListItem().setTitle('方法').setChoiceValues([
    '1. PCIA',
    '2. PCEA',
    '3. Intrathecal Morphine',
    '4. Nerve block'
  ]).setRequired(true);
}

function addMedicationSection_(form) {
  form.addPageBreakItem().setTitle('藥物與配方');

  addOptionalList_(form, 'OPIOIDS - Morphine', ['未使用', '0.2 mg', '0.3 mg', '其他']);
  addOptionalList_(form, 'OPIOIDS - Fentanyl', ['未使用', '6 ml', '14 ml', '20 ml', '其他']);
  addOptionalList_(form, 'LOCAL - 1% Ropivacaine', ['未使用', '5 ml', '10 ml', '20 ml', '40 ml', '其他']);
  addOptionalList_(form, 'LOCAL - 0.5% marcaine', ['未使用', '使用', '其他']);
  addOptionalList_(form, 'ANESTHESICS - N/S or 2% lidocaine', ['未使用', 'N/S 226 ml', 'N/S 241 ml', 'N/S 400 ml', '2% Lidocaine 10 ml', '2% Lidocaine 20 ml', '其他']);
  addOptionalList_(form, 'NMDA blocker - Ketamine', ['未使用', '5 mg', '其他']);
  addOptionalList_(form, 'a2-blocker - Epinephrine', ['未使用', '0.1 ml', '0.2 ml', '其他']);
  addOptionalList_(form, 'Antiemetic - Droperidol', ['未使用', '5 mg', '其他']);
  form.addParagraphTextItem().setTitle('藥物配方補充說明').setRequired(false);
}

function addPainDailySection_(form) {
  const sideEffectChoices = [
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

  const days = [
    '術後當天',
    '術後第一天',
    '術後第二天',
    '術後第三天',
    '術後第四天',
    '術後第五天',
    '術後第六天'
  ];

  form.addPageBreakItem().setTitle('每日疼痛評估');
  days.forEach(function(day) {
    form.addSectionHeaderItem().setTitle(day);
    form.addListItem().setTitle(day + ' - VAPS（咳嗽時）')
      .setChoiceValues(vapsChoices_())
      .setRequired(false);
    form.addListItem().setTitle(day + ' - VAPS（休息時）')
      .setChoiceValues(vapsChoices_())
      .setRequired(false);
    form.addListItem().setTitle(day + ' - Side effect')
      .setChoiceValues(sideEffectChoices)
      .setRequired(false);
    form.addTextItem().setTitle(day + ' - Total dose').setRequired(false);
  });
}

function addOutcomeSection_(form) {
  form.addPageBreakItem().setTitle('結果、移除與備註');

  form.addListItem().setTitle('滿意度')
    .setChoiceValues(numberChoices_(0, 10))
    .setRequired(false);

  form.addListItem().setTitle('住院期間有無副作用')
    .setChoiceValues(['0 = none', '1 = yes'])
    .setRequired(false);

  form.addCheckboxItem().setTitle('副作用種類')
    .setChoiceValues([
      'V = vomiting & nausea',
      'P = pruritus',
      'N = Nightmare',
      'M = limbs numbness',
      'U = urine retention',
      'D = dizziness',
      'S = skin rash',
      '其他'
    ])
    .setRequired(false);

  form.addDateTimeItem().setTitle('拔除 PCEA 日期、時間').setRequired(false);
  form.addTextItem().setTitle('移除者').setRequired(false);
  form.addParagraphTextItem().setTitle('備註').setRequired(false);
  form.addTextItem().setTitle('金額').setRequired(false);
}

function addOptionalList_(form, title, choices) {
  form.addListItem().setTitle(title).setChoiceValues(choices).setRequired(false);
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
