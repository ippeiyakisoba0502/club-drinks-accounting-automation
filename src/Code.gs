const CONFIG = {
  inputSheetName: 'インプットシート',
  baseSheetName: '【編集不可】ベース',
  styleSheetName: 'サンプル結果',
  outputSuffix: '_会計結果',
  timezone: 'Asia/Tokyo',
  memberStartRow: 5,
  outputMemberStartRow: 9,
  maxImportRows: 1000,
  memberSheetNames: ['メンバー受付・損益計算', 'メンバー受付・損益計算_backup']
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('会計自動化')
    .addItem('会計結果を生成', 'generateAccountingResults')
    .addToUi();
}

function generateAccountingResults() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const inputSheet = mustGetSheet_(ss, CONFIG.inputSheetName);
  const baseSheet = mustGetSheet_(ss, CONFIG.baseSheetName);
  const styleSheet = ss.getSheetByName(CONFIG.styleSheetName) || baseSheet;

  const members = readMembers_(inputSheet);
  const events = readEvents_(inputSheet);
  if (members.length === 0) throw new Error('インプットシートにメンバーがありません。');
  if (events.length === 0) throw new Error('インプットシートに開始日と会計シートリンクがあるイベントがありません。');

  const outputName = uniqueSheetName_(
    ss,
    Utilities.formatDate(new Date(), CONFIG.timezone, 'yyyyMMdd') + CONFIG.outputSuffix
  );
  const outputSheet = baseSheet.copyTo(ss).setName(outputName);
  clearSheetTabColor_(outputSheet);
  ss.setActiveSheet(outputSheet);

  const eventData = events.map(loadEventData_);
  buildOutputSheet_(outputSheet, members, eventData, styleSheet);
  assertOutputMembersMatchInput_(outputSheet, members);

  SpreadsheetApp.getUi().alert('会計結果シートを作成しました: ' + outputName);
}

function readMembers_(inputSheet) {
  const lastRow = inputSheet.getLastRow();
  if (lastRow < CONFIG.memberStartRow) return [];
  const values = inputSheet.getRange(CONFIG.memberStartRow, 2, lastRow - CONFIG.memberStartRow + 1, 2).getValues();
  const seen = new Set();
  const members = [];
  values.forEach(row => {
    const name = String(row[0] || '').trim();
    if (!name || seen.has(name)) return;
    seen.add(name);
    members.push({ name, cbTarget: row[1] === true });
  });
  return members;
}

function readEvents_(inputSheet) {
  const lastRow = inputSheet.getLastRow();
  if (lastRow < CONFIG.memberStartRow) return [];
  const values = inputSheet.getRange(CONFIG.memberStartRow, 5, lastRow - CONFIG.memberStartRow + 1, 2).getValues();
  return values
    .map(row => ({ date: normalizeDate_(row[0]), url: String(row[1] || '').trim() }))
    .filter(event => event.date && event.url)
    .map(event => ({ ...event, spreadsheetId: extractSpreadsheetId_(event.url) }))
    .filter(event => event.spreadsheetId);
}

function assertOutputMembersMatchInput_(outputSheet, members) {
  const outputNames = outputSheet
    .getRange(CONFIG.outputMemberStartRow, 1, members.length, 1)
    .getValues()
    .map(row => String(row[0] || '').trim());
  const expectedNames = members.map(member => member.name);
  const matches = expectedNames.length === outputNames.length &&
    expectedNames.every((name, index) => name === outputNames[index]);
  if (!matches) {
    throw new Error('出力シートのメンバー一覧がインプットシートと一致していません。');
  }
}

function loadEventData_(event) {
  const sourceSs = SpreadsheetApp.openById(event.spreadsheetId);
  const memberSheet = firstExistingSheet_(sourceSs, CONFIG.memberSheetNames);
  if (!memberSheet) throw new Error(sourceSs.getName() + ' にメンバー受付・損益計算シートがありません。');

  const friendSheetName = Utilities.formatDate(event.date, CONFIG.timezone, 'MMdd') + '友達記入';
  const friendSheet = sourceSs.getSheetByName(friendSheetName) ||
    sourceSs.getSheets().find(sheet => /友達記入$/.test(sheet.getName()));
  if (!friendSheet) throw new Error(sourceSs.getName() + ' に友達記入シートがありません。');

  return {
    date: event.date,
    spreadsheetId: event.spreadsheetId,
    sourceName: sourceSs.getName(),
    attendanceByMember: readAttendanceByMember_(memberSheet),
    friendsByMember: readFriendsByMember_(friendSheet),
    actualIn: numberOrZero_(memberSheet.getRange('K27').getValue()),
    actualOut: numberOrZero_(memberSheet.getRange('K34').getValue())
  };
}

function buildOutputSheet_(sheet, members, eventData, styleSheet) {
  const eventCount = eventData.length;
  const desiredCols = 1 + eventCount * 2 + 5;
  const finalCashbackRow = CONFIG.outputMemberStartRow + members.length + 7;
  const desiredRows = Math.max(finalCashbackRow, styleSheet.getMaxRows());
  resizeSheet_(sheet, desiredRows, desiredCols);
  applyTemplateUi_(styleSheet, sheet, desiredRows, desiredCols, eventCount);

  const lastCol = sheet.getMaxColumns();
  const lastRow = sheet.getMaxRows();
  sheet.getRange(1, 1, lastRow, lastCol).clearContent().clearDataValidations();

  sheet.getRange('A1:A6').setValues([['開催日'], ['メンバー数'], ['友人数'], ['IN'], ['OUT'], ['CF']]);
  sheet.getRange('A8').setValue('メンバー');
  sheet.getRange(CONFIG.outputMemberStartRow, 1, members.length, 1).setValues(members.map(member => [member.name]));

  eventData.forEach((event, index) => {
    const col = 2 + index * 2;
    const attendanceCol = columnLetter_(col);
    const friendCol = columnLetter_(col + 1);
    const dateLabel = Utilities.formatDate(event.date, CONFIG.timezone, 'yyyy/M/d');
    const eventValues = members.map(member => [
      event.attendanceByMember.get(member.name) === true,
      event.friendsByMember.get(member.name) || 0
    ]);

    sheet.getRange(1, col).setValue(dateLabel);
    sheet.getRange(2, col).setFormula('=COUNTIF(' + attendanceCol + CONFIG.outputMemberStartRow + ':' + attendanceCol + (CONFIG.outputMemberStartRow + members.length - 1) + ',TRUE)');
    sheet.getRange(3, col).setFormula('=SUM(' + friendCol + CONFIG.outputMemberStartRow + ':' + friendCol + (CONFIG.outputMemberStartRow + members.length - 1) + ')');
    sheet.getRange(4, col).setValue(event.actualIn);
    sheet.getRange(5, col).setValue(event.actualOut);
    sheet.getRange(6, col).setFormula('=' + attendanceCol + '4-' + attendanceCol + '5');
    sheet.getRange(6, col + 1).setFormula('=IF(' + attendanceCol + '6>=0,"黒","赤")');
    sheet.getRange(8, col, 1, 2).setValues([['メンバー\n参加有無', '友人人数']]);
    sheet.getRange(CONFIG.outputMemberStartRow, col, members.length, 2).setValues(eventValues);

    const checkboxRange = sheet.getRange(CONFIG.outputMemberStartRow, col, members.length, 1);
    checkboxRange.setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
    checkboxRange.setHorizontalAlignment('center');
  });

  const summaryCol = 2 + eventCount * 2;
  sheet.getRange(8, summaryCol, 1, 5).setValues([[
    '友人合計',
    '×500',
    'サークル\n支払数\n(全8回)',
    '×2000\n(参加費)',
    'CB合計'
  ]]);

  const formulas = [];
  for (let i = 0; i < members.length; i++) {
    const row = CONFIG.outputMemberStartRow + i;
    const friendRefs = [];
    const attendanceRefs = [];
    for (let eventIndex = 0; eventIndex < eventCount; eventIndex++) {
      const col = 2 + eventIndex * 2;
      attendanceRefs.push(columnLetter_(col) + row);
      friendRefs.push(columnLetter_(col + 1) + row);
    }
    const friendTotalCol = columnLetter_(summaryCol);
    const x500Col = columnLetter_(summaryCol + 1);
    const circleCountCol = columnLetter_(summaryCol + 2);
    const x2000Col = columnLetter_(summaryCol + 3);
    const cbFormula = 'IFERROR(VLOOKUP($A' + row + ',\'' + CONFIG.inputSheetName + '\'!$B$5:$C$1000,2,FALSE),FALSE)';
    formulas.push([
      '=SUM(' + friendRefs.join(',') + ')',
      '=IF(' + cbFormula + ',' + friendTotalCol + row + '*500,0)',
      '=' + attendanceRefs.map(ref => 'N(' + ref + ')').join('+'),
      '=IF(' + cbFormula + ',' + circleCountCol + row + '*2000,0)',
      '=' + x500Col + row + '+' + x2000Col + row
    ]);
  }
  sheet.getRange(CONFIG.outputMemberStartRow, summaryCol, members.length, 5).setFormulas(formulas);
  buildCashbackBreakdown_(sheet, summaryCol, members.length, styleSheet);

  sheet.getRange(8, 1, 1, desiredCols).setWrap(true).setHorizontalAlignment('center').setVerticalAlignment('middle');
}

function buildCashbackBreakdown_(sheet, summaryCol, memberCount, styleSheet) {
  const memberEndRow = CONFIG.outputMemberStartRow + memberCount - 1;
  const totalRow = memberEndRow + 1;
  const headerRow = totalRow + 2;
  const firstDenominationRow = headerRow + 1;
  const finalRow = firstDenominationRow + 4;
  const cbTotalCol = summaryCol + 4;
  const yenCol = summaryCol + 2;
  const countCol = summaryCol + 3;
  const subtotalCol = summaryCol + 4;
  const cbTotalLetter = columnLetter_(cbTotalCol);
  const countLetter = columnLetter_(countCol);

  sheet.getRange(totalRow, subtotalCol - 1).setValue('合計→');
  sheet.getRange(totalRow, subtotalCol).setFormula('=SUM(' + cbTotalLetter + CONFIG.outputMemberStartRow + ':' + cbTotalLetter + memberEndRow + ')');
  sheet.getRange(headerRow, yenCol, 1, 3).setValues([['円', '枚', '小計']]);
  sheet.getRange(firstDenominationRow, yenCol, 4, 1).setValues([['500円'], ['1000円'], ['5000円'], ['10000円']]);

  const amountRange = '$' + cbTotalLetter + '$' + CONFIG.outputMemberStartRow + ':$' + cbTotalLetter + '$' + memberEndRow;
  const countFormulas = [
    '=SUM(ARRAYFORMULA(QUOTIENT(MOD(' + amountRange + ',1000),500)))',
    '=SUM(ARRAYFORMULA(QUOTIENT(MOD(' + amountRange + ',5000),1000)))',
    '=SUM(ARRAYFORMULA(QUOTIENT(MOD(' + amountRange + ',10000),5000)))',
    '=SUM(ARRAYFORMULA(QUOTIENT(' + amountRange + ',10000)))'
  ];
  sheet.getRange(firstDenominationRow, countCol, 4, 1).setFormulas(countFormulas.map(formula => [formula]));

  const denominationValues = [500, 1000, 5000, 10000];
  const subtotalFormulas = denominationValues.map((amount, index) => ['=' + countLetter + (firstDenominationRow + index) + '*' + amount]);
  sheet.getRange(firstDenominationRow, subtotalCol, 4, 1).setFormulas(subtotalFormulas);
  sheet.getRange(finalRow, subtotalCol - 1).setValue('合計→');
  sheet.getRange(finalRow, subtotalCol).setFormula('=SUM(' + columnLetter_(subtotalCol) + firstDenominationRow + ':' + columnLetter_(subtotalCol) + (firstDenominationRow + 3) + ')');
  applyCashbackBreakdownUi_(styleSheet, sheet, yenCol, subtotalCol, totalRow, finalRow);
}

function applyCashbackBreakdownUi_(templateSheet, outputSheet, startCol, endCol, startRow, endRow) {
  const templateHasCashbackUi = templateSheet.getMaxRows() >= 45 && templateSheet.getMaxColumns() >= 8;
  if (!templateHasCashbackUi) return;
  templateSheet.getRange(38, 6, 8, 3)
    .copyFormatToRange(outputSheet, startCol, endCol, startRow, endRow);
}

function clearSheetTabColor_(sheet) {
  try {
    sheet.setTabColor(null);
  } catch (error) {
    sheet.setTabColor('#ffffff');
  }
}

function applyTemplateUi_(templateSheet, outputSheet, desiredRows, desiredCols, eventCount) {
  const copyRows = Math.min(templateSheet.getMaxRows(), desiredRows);
  const summaryCol = 2 + eventCount * 2;

  templateSheet.getRange(1, 1, copyRows, 1)
    .copyFormatToRange(outputSheet, 1, 1, 1, copyRows);
  outputSheet.setColumnWidth(1, templateSheet.getColumnWidth(1));

  for (let eventIndex = 0; eventIndex < eventCount; eventIndex++) {
    const eventCol = 2 + eventIndex * 2;
    templateSheet.getRange(1, 2, copyRows, 2)
      .copyFormatToRange(outputSheet, eventCol, eventCol + 1, 1, copyRows);
    outputSheet.setColumnWidth(eventCol, templateSheet.getColumnWidth(2));
    outputSheet.setColumnWidth(eventCol + 1, templateSheet.getColumnWidth(3));
  }

  if (templateSheet.getMaxColumns() >= 8) {
    templateSheet.getRange(1, 4, copyRows, 5)
      .copyFormatToRange(outputSheet, summaryCol, summaryCol + 4, 1, copyRows);
    for (let offset = 0; offset < 5; offset++) {
      outputSheet.setColumnWidth(summaryCol + offset, templateSheet.getColumnWidth(4 + offset));
    }
  }

  for (let row = 1; row <= desiredRows; row++) {
    const templateRow = Math.min(row, templateSheet.getMaxRows());
    outputSheet.setRowHeight(row, templateSheet.getRowHeight(templateRow));
  }
  outputSheet.setFrozenRows(templateSheet.getFrozenRows());
  outputSheet.setFrozenColumns(templateSheet.getFrozenColumns());
}

function readAttendanceByMember_(memberSheet) {
  const lastRow = Math.min(memberSheet.getLastRow(), CONFIG.maxImportRows);
  if (lastRow < 4) return new Map();
  const values = memberSheet.getRange(4, 3, lastRow - 3, 3).getValues();
  const map = new Map();
  values.forEach(row => {
    const name = String(row[0] || '').trim();
    if (!name) return;
    map.set(name, row[1] === true);
  });
  return map;
}

function readFriendsByMember_(friendSheet) {
  const lastRow = Math.min(friendSheet.getLastRow(), CONFIG.maxImportRows);
  if (lastRow < 6) return new Map();
  const values = friendSheet.getRange(6, 2, lastRow - 5, 4).getValues();
  const map = new Map();
  values.forEach(row => {
    const member = String(row[0] || '').trim();
    const checked = row[3] === true;
    if (!member || !checked) return;
    map.set(member, (map.get(member) || 0) + 1);
  });
  return map;
}

function resizeSheet_(sheet, desiredRows, desiredCols) {
  if (sheet.getMaxRows() < desiredRows) sheet.insertRowsAfter(sheet.getMaxRows(), desiredRows - sheet.getMaxRows());
  if (sheet.getMaxRows() > desiredRows) sheet.deleteRows(desiredRows + 1, sheet.getMaxRows() - desiredRows);
  if (sheet.getMaxColumns() < desiredCols) sheet.insertColumnsAfter(sheet.getMaxColumns(), desiredCols - sheet.getMaxColumns());
  if (sheet.getMaxColumns() > desiredCols) sheet.deleteColumns(desiredCols + 1, sheet.getMaxColumns() - desiredCols);
}

function uniqueSheetName_(ss, baseName) {
  if (!ss.getSheetByName(baseName)) return baseName;
  for (let i = 2; i < 100; i++) {
    const candidate = baseName + '_' + i;
    if (!ss.getSheetByName(candidate)) return candidate;
  }
  throw new Error('作成可能なシート名が見つかりません: ' + baseName);
}

function firstExistingSheet_(ss, names) {
  for (const name of names) {
    const sheet = ss.getSheetByName(name);
    if (sheet) return sheet;
  }
  return null;
}

function mustGetSheet_(ss, name) {
  const sheet = ss.getSheetByName(name);
  if (!sheet) throw new Error('シートが見つかりません: ' + name);
  return sheet;
}

function extractSpreadsheetId_(url) {
  const match = String(url || '').match(/\/spreadsheets\/d\/([a-zA-Z0-9-_]+)/);
  return match ? match[1] : '';
}

function normalizeDate_(value) {
  if (value instanceof Date && !isNaN(value.getTime())) return value;
  if (!value) return null;
  const date = new Date(value);
  return isNaN(date.getTime()) ? null : date;
}

function numberOrZero_(value) {
  if (typeof value === 'number') return value;
  const parsed = Number(String(value || '').replace(/[^0-9.-]/g, ''));
  return isNaN(parsed) ? 0 : parsed;
}

function columnLetter_(columnNumber) {
  let number = columnNumber;
  let letter = '';
  while (number > 0) {
    const remainder = (number - 1) % 26;
    letter = String.fromCharCode(65 + remainder) + letter;
    number = Math.floor((number - 1) / 26);
  }
  return letter;
}
