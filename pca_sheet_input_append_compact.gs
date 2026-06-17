const CFG = { id: '1Jp6sfojrjxlLKc2f1XwbFtuLi0helsaX0X414Vlx960', input: '新增紀錄', start: 22, gids: {1:1001355400,2:785276449,3:1836909021,4:1752017616,5:148605330,6:560302062,7:1689076004,8:1870113293,9:1573101325,10:1563694780,11:337047295,12:86731692} };

function onOpen() {
  SpreadsheetApp.getUi().createMenu('PCA 紀錄')
    .addItem('建立輸入區', 'setupPCAInputSheet')
    .addItem('新增紀錄', 'buttonPCARecord')
    .addToUi();
}

function buttonPCARecord() {
  const ss = getSS(), sh = ss.getSheetByName(CFG.input), fs = fields();
  try { addPCARecord(); }
  catch (err) { ss.toast(err.message || String(err), 'PCA 紀錄錯誤', 8); }
}

function setupPCAInputSheet() {
  const ss = getSS(), sh = ss.getSheetByName(CFG.input) || ss.insertSheet(CFG.input, 0);
  sh.clear(); sh.setColumnWidths(1, 1, 190); sh.setColumnWidths(2, 1, 360); sh.setColumnWidths(3, 1, 140);
  sh.getRange('A1:C1').merge().setValue('術後止痛新增紀錄').setFontWeight('bold').setFontSize(16).setBackground('#d9ead3');
  const fs = fields(), rows = fs.map(f => [f[0], '', f[3] || '']);
  sh.getRange(2, 1, rows.length, 3).setValues(rows);
  sh.getRange(2, 1, rows.length, 1).setFontWeight('bold').setBackground('#f3f6f4');
  sh.getRange(2, 2, rows.length, 1).setBackground('#fffef2');
  fs.forEach((f, i) => {
    const c = sh.getRange(i + 2, 2);
    if (f[2] === 'date') c.setNumberFormat('yyyy/mm/dd').setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).build());
    if (f[2] === 'datetime') c.setNumberFormat('yyyy/mm/dd hh:mm').setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).build());
    if (Array.isArray(f[2])) c.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(f[2], true).setAllowInvalid(false).build());
  });
  sh.getRange(rows.length + 4, 1, 1, 3).merge().setValue('填完後按上方選單「PCA 紀錄 > 新增紀錄」，或把按鈕指定到 addPCARecord。').setBackground('#cfe2f3');
}

function addPCARecord() {
  const ss = getSS(), inp = ss.getSheetByName(CFG.input);
  if (!inp) throw new Error('請先執行 setupPCAInputSheet');
  const fs = fields(), vals = inp.getRange(2, 2, fs.length, 1).getValues().flat(), t = target(ss, vals[0]), map = headers(t);
  const missing = fs.filter((f, i) => f[4] && vals[i] === '').map(f => f[0]);
  if (missing.length) throw new Error('尚未填寫：' + missing.join('、'));
  const row = Array(t.getLastColumn()).fill('');
  fs.forEach((f, i) => { if (f[1] && map[f[1]]) row[map[f[1]] - 1] = norm(f[1], vals[i]); });
  if (map['日期']) row[map['日期'] - 1] = "'" + dateText(vals[0]);
  const r = nextRow(t, map), m = monthOf(vals[0]); if (t.getName() !== m + '月') throw new Error('安全停止：日期是' + m + '月，但準備寫入「' + t.getName() + '」');
  stdFmt(t, r, row.length, map);
  t.setColumnWidth(1, 90); t.getRange(r, 1).setNumberFormat('@'); t.getRange(r, 1, 1, row.length).setValues([row]);
  inp.getRange(2, 2, fs.length, 1).clearContent();
  ss.toast('已新增到「' + t.getName() + '」第 ' + r + ' 列', 'PCA 紀錄', 5);
}

function fields() {
  const n = nums(0, 10), age = nums(0, 120), se = ['0 = none','V = vomiting & nausea','P = pruritus','N = Nightmare','M = limbs numbness','U = urine retention','D = dizziness','S = skin rash','F = 假日未評估','E = 機器已收回或出院','L = 病患鎮定安眠','OP = 手術中未遇','其他'];
  const f = [
    ['日期','日期','date','',1], ['年紀','年紀',age,'',1], ['性別','性別',['1. 男','2. 女','1','2'],'',1],
    ['病歷號','病歷號',null,'',1], ['科別','科別',['CS','CVS','GS','GU','GYN','OBS','ORTH','其他'],'',1],
    ['手術部位','手術部位',['1. 胸部','2. 腹部','3. 下肢','4. 胸腹部','5. 其它','6. 背部','1','2','3','4','5','6'],'',1],
    ['主治醫師','主治醫師',['1. 姜翰良','2. 何牧','3. 溫淮緯','4. 蔡蕙憶','5. 林毓祺','6. 其他','1','2','3','4','5','6']],
    ['住院醫師','住院醫師'], ['方法','方法',['1. PCIA','2. PCEA','3. Intrathecal Morphine','4. Nerve block','1','2','3','4'],'',1],
    ['Morphine','OPIOIDS',['未使用','0.2','0.3','100','其他']], ['Fentanyl','Unnamed: 10',['未使用','6','14','20','其他']],
    ['1% Ropivacaine','LOCAL',['未使用','使用','5ml','10ml','20ml','40ml','其他']], ['0.5% marcaine','LOCAL.1',['未使用','使用','其他']],
    ['ANESTHESICS','ANESTHESICS',['未使用','N/S 226ml','N/S 241ml','N/S 400ml','2% Lidocaine','其他']],
    ['NMDA blocker','NMDA blocker',['未使用','Ketamine 5mg','其他']], ['a2-blocker','a2-blocker',['未使用','Epinephrine 0.1ml','Epinephrine 0.2ml','其他']],
    ['Antiemetic','Antiemetic',['未使用','Droperidol 5mg','其他']]
  ];
  [['術後當天','術後當天','Unnamed: 18','Unnamed: 19','Unnamed: 20'],['術後第一天','  術 後 第 一 天','Unnamed: 22','Unnamed: 23','Unnamed: 24'],['術後第二天','  術 後 第 二 天','Unnamed: 26','Unnamed: 27','Unnamed: 28'],['術後第三天','  術 後 第 三 天','Unnamed: 30','Unnamed: 31','Unnamed: 32'],['術後第四天','   術 後 第 四 天','Unnamed: 34','Unnamed: 35','Unnamed: 36'],['術後第五天','  術 後 第 五 天','Unnamed: 38','Unnamed: 39','Unnamed: 40'],['術後第六天','  術 後 第 六 天','Unnamed: 42','Unnamed: 43','Unnamed: 44']]
    .forEach(d => { f.push([d[0] + ' 咳嗽VAPS', d[1], ['無法評估'].concat(n)]); f.push([d[0] + ' 休息VAPS', d[2], ['無法評估'].concat(n)]); f.push([d[0] + ' Side effect', d[3], se]); f.push([d[0] + ' Total dose', d[4]]); });
  return f.concat([['滿意度','滿意度',n], ['住院期間有無副作用','住院期間有無副作用',['0 = none','1 = yes','0','1']], ['拔除PCEA日期、時間','拔除PCEA日期、時間','datetime'], ['移除者','移除者'], ['備註','備註'], ['金額','金額']]);
}

function target(ss, d) { const m = monthOf(d), gid = CFG.gids[m], s = ss.getSheets().find(x => x.getSheetId() === gid); if (!s) throw new Error('找不到 ' + m + '月頁籤 gid=' + gid); return s; }
function monthOf(d) { if (d instanceof Date && !isNaN(d)) return d.getMonth() + 1; const s = String(d), a = s.match(/(?:\\d{4}[\\/.-]|\\d{4}年)?\\s*(\\d{1,2})\\s*(?:月|[\\/.-])/); if (a) return Number(a[1]); throw new Error('日期格式讀不到月份：' + s); }
function dateText(d) { if (d instanceof Date && !isNaN(d)) return Utilities.formatDate(d, 'Asia/Taipei', 'yyyy/M/d'); return String(d).replace(/年/g,'/').replace(/月/g,'/').replace(/日/g,'').replace(/\/+/g,'/'); }
function norm(h, v) { const code = ['性別','手術部位','主治醫師','方法']; const s = String(v || ''); const a = s.match(/^(\d+)/); return code.includes(h) && a ? Number(a[1]) : v; }
function stdFmt(sh, r, w, m) { const rg = sh.getRange(r, 1, 1, w); rg.setBackground('#ffffff').setFontFamily('PMingLiu').setFontSize(10).setFontColor('#000000').setHorizontalAlignment('right').setBorder(true,true,true,true,true,true,'#000000',SpreadsheetApp.BorderStyle.SOLID); if (m['科別']) sh.getRange(r, m['科別']).setHorizontalAlignment('left'); if (m['病歷號']) sh.getRange(r, m['病歷號']).setBackground('#ffff00'); }
function getSS() { return SpreadsheetApp.getActive() || SpreadsheetApp.openById(CFG.id); }
function headers(sh) { const h = sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0], m = {}; h.forEach((x, i) => { if (x && !m[x]) m[x] = i + 1; }); return m; }
function nextRow(sh, m) { const c1 = m['日期'] || 1, c2 = m['病歷號'] || 4, last = Math.max(sh.getLastRow(), CFG.start), n = last - CFG.start + 1, a = sh.getRange(CFG.start, c1, n, 1).getDisplayValues(), b = sh.getRange(CFG.start, c2, n, 1).getDisplayValues(); let r = CFG.start - 1; for (let i = 0; i < n; i++) if (a[i][0] || b[i][0]) r = CFG.start + i; return r + 1; }
function fmtRow(sh, m, r) { const c1 = m['日期'] || 1, c2 = m['病歷號'] || 4, n = Math.max(1, r - CFG.start), a = sh.getRange(CFG.start, c1, n, 1).getDisplayValues(), b = sh.getRange(CFG.start, c2, n, 1).getDisplayValues(); for (let i = 0; i < n; i++) if (a[i][0] && b[i][0]) return CFG.start + i; return Math.max(CFG.start, r - 1); }
function nums(a, b) { const x = []; for (let i = a; i <= b; i++) x.push(String(i)); return x; }
