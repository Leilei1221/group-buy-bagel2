// === 含運組合的商品（p00 + 加購品）===
const COMBO_PRODUCTS = [
  { id: 'p00', name: '必吃果果8入組（含運）', price: 622 },
  { id: 'p02', name: '草莓果果2入組', price: 107 },
  { id: 'p04', name: '草莓果果', price: 61 },
  { id: 'p14', name: '貝也納-奶糖莓莓', price: 68 },
  { id: 'p19', name: '銅鑼燒-冬戀草莓', price: 330 },
  { id: 'p10', name: '乳酪三美莓貝果', price: 61 },
  { id: 'p01', name: '花言巧語2入組', price: 107 },
  { id: 'p03', name: '花言巧語', price: 61 },
  { id: 'p05', name: '可可藍莓重乳酪', price: 61 },
  { id: 'p07', name: '藍莓果果', price: 56 },
  { id: 'p08', name: '芋見乳酪', price: 73 },
  { id: 'p09', name: '可可×堅果×莓果', price: 61 },
  { id: 'p06', name: '厚醬原味奶酥', price: 73 },
  { id: 'p11', name: '奶油香蒜', price: 73 },
  { id: 'p12', name: '脆皮起司', price: 46 },
  { id: 'p13', name: '經典黃金貝果', price: 38 },
  { id: 'p15', name: '貝也納-咖啡核桃', price: 63 },
  { id: 'p16', name: '貝也納-經典奶糖', price: 58 },
  { id: 'p17', name: '法國麵包-原味麥香', price: 38 },
  { id: 'p18', name: '法國麵包-奶油香蒜', price: 63 },
  { id: 'p20', name: '銅鑼燒-食好紅豆', price: 300 },
  { id: 'p21', name: '銅鑼燒-經典原味', price: 270 },
];

// === 單品的商品（不含 p00）===
const SINGLE_PRODUCTS = COMBO_PRODUCTS.filter(p => p.id !== 'p00');

// 所有商品（用於 doPost 解析）
const ALL_PRODUCTS = COMBO_PRODUCTS;

function getOrCreateSpreadsheet() {
  const props = PropertiesService.getScriptProperties();
  let ssId = props.getProperty('SPREADSHEET_ID');
  if (ssId) {
    try { return SpreadsheetApp.openById(ssId); } catch(e) {}
  }
  const ss = SpreadsheetApp.create('幾隻貓×布朗主廚貝果補貨團 訂單');
  props.setProperty('SPREADSHEET_ID', ss.getId());

  // 建立兩個分頁
  const comboSheet = ss.getActiveSheet();
  comboSheet.setName('含運組合訂單');
  setupHeaders(comboSheet, COMBO_PRODUCTS);

  const singleSheet = ss.insertSheet('單品訂單');
  setupHeaders(singleSheet, SINGLE_PRODUCTS);

  return ss;
}

function getOrCreateTab(ss, sheetName, productList) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    setupHeaders(sheet, productList);
  } else if (!sheet.getRange(1, 3).getValue()) {
    setupHeaders(sheet, productList);
  }
  return sheet;
}

function setupHeaders(sheet, productList) {
  const headers = ['時間戳記', '姓名'];
  productList.forEach(p => headers.push(p.name + '\n$' + p.price));
  headers.push('訂購摘要', '總金額（元）', '備註及回覆');

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setBackground('#5c3317')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sheet.setRowHeight(1, 48);

  sheet.setColumnWidth(1, 155);
  sheet.setColumnWidth(2, 75);
  for (let i = 0; i < productList.length; i++) {
    sheet.setColumnWidth(3 + i, 78);
  }
  const baseCol = 3 + productList.length;
  sheet.setColumnWidth(baseCol, 220);
  sheet.setColumnWidth(baseCol + 1, 90);
  sheet.setColumnWidth(baseCol + 2, 160);

  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(2);
}

function doPost(e) {
  const params = e.parameter;
  const name = params.name || '';
  const summary = params.summary || '';
  const total = parseInt(params.total || '0', 10);
  const address = params.address || '';
  const freeShip = params.freeShip || '';
  const note = params.note || '';

  // 判斷：有買 p00 → 含運組合分頁，沒有 → 單品分頁
  const hasCombo = parseInt(params['p00'] || '0', 10) > 0;
  const sheetName = hasCombo ? '含運組合訂單' : '單品訂單';
  const productList = hasCombo ? COMBO_PRODUCTS : SINGLE_PRODUCTS;

  const ss = getOrCreateSpreadsheet();
  const sheet = getOrCreateTab(ss, sheetName, productList);

  const row = [];
  row.push(Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy/MM/dd HH:mm:ss'));
  row.push(name);

  const itemLines = [];
  productList.forEach(p => {
    const q = parseInt(params[p.id] || '0', 10);
    row.push(q > 0 ? q : '');
    if (q > 0) itemLines.push(p.name + ' ' + q + '份 單價' + p.price + '元');
  });

  row.push(summary);
  row.push(total);

  const replyMsg = name + '你好，你所訂購的產品如下：' + itemLines.join('、') +
    '、總金額：' + total + '元' +
    '、免運：' + freeShip +
    (address ? '、地址：' + address : '') +
    (note ? '\n備註：' + note : '');
  row.push(replyMsg);

  const newRow = sheet.getLastRow() + 1;
  sheet.getRange(newRow, 1, 1, row.length).setValues([row]);

  const qtyRange = sheet.getRange(newRow, 3, 1, productList.length);
  qtyRange.setHorizontalAlignment('center');

  const bgColor = (newRow % 2 === 0) ? '#fdf6ef' : '#ffffff';
  sheet.getRange(newRow, 1, 1, row.length).setBackground(bgColor);

  const baseCol = 3 + productList.length;
  sheet.getRange(newRow, baseCol, 1, 1).setWrap(true);
  sheet.getRange(newRow, baseCol + 2, 1, 1).setWrap(true);

  return ContentService.createTextOutput(JSON.stringify({ status: 'ok' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSpreadsheetUrl() {
  const props = PropertiesService.getScriptProperties();
  const ssId = props.getProperty('SPREADSHEET_ID');
  if (ssId) {
    Logger.log('試算表網址: https://docs.google.com/spreadsheets/d/' + ssId);
    return 'https://docs.google.com/spreadsheets/d/' + ssId;
  }
  Logger.log('尚未建立試算表，請先送出一筆訂單');
  return null;
}
