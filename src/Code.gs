const CONFIG = {
  inputSheetName: 'インプットシート',
  baseSheetName: '【編集不可】ベース',
  styleSheetName: 'サンプル結果',
  outputSuffix: '_会計結果',
  timezone: 'Asia/Tokyo',
  memberStartRow: 5,
  outputHeaderRow: 9,
  outputMemberStartRow: 10,
  maxImportRows: 1000,
  memberSheetNames: ['メンバー受付・損益計算', 'メンバー受付・損益計算_backup']
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('会計サマリ作成')
    .addItem('実行', 'generateAccountingResults')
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
  const values = inputSheet.getRange(CONFIG.memberStartRow, 5, lastRow - CONFIG.memberStartRow + 1, 3).getValues();
  return values
    .map((row, index) => ({
      rowNumber: CONFIG.memberStartRow + index,
      date: normalizeDate_(row[0]),
      url: String(row[1] || '').trim(),
      participationFee: numberOrNull_(row[2])
    }))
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

  const participationFee = event.participationFee !== null
    ? event.participationFee
    : numberOrNull_(memberSheet.getRange('K24').getValue());
  if (participationFee === null) throw new Error(sourceSs.getName() + ' の参加費が取得できません。');

  return {
    date: event.date,
    spreadsheetId: event.spreadsheetId,
    sourceName: sourceSs.getName(),
    participationFee,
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

  sheet.getRange('A1:A7').setValues([['開催日'], ['メンバー数'], ['友人数'], ['参加費'], ['IN'], ['OUT'], ['CF']]);
  sheet.getRange(CONFIG.outputHeaderRow, 1).setValue('メンバー');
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
    sheet.getRange(4, col).setValue(event.participationFee);
    sheet.getRange(5, col).setValue(event.actualIn);
    sheet.getRange(6, col).setValue(event.actualOut);
    sheet.getRange(7, col).setFormula('=' + attendanceCol + '5-' + attendanceCol + '6');
    sheet.getRange(7, col + 1).setFormula('=IF(' + attendanceCol + '7>=0,"黒","赤")');
    sheet.getRange(CONFIG.outputHeaderRow, col, 1, 2).setValues([['メンバー\n参加有無', '友人人数']]);
    sheet.getRange(CONFIG.outputMemberStartRow, col, members.length, 2).setValues(eventValues);

    const checkboxRange = sheet.getRange(CONFIG.outputMemberStartRow, col, members.length, 1);
    checkboxRange.setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
    checkboxRange.setHorizontalAlignment('center');
  });

  const summaryCol = 2 + eventCount * 2;
  sheet.getRange(CONFIG.outputHeaderRow, summaryCol, 1, 5).setValues([[
    '友人合計',
    '×500',
    '参加費支払\n回数合計',
    '×各参加費',
    'CB合計'
  ]]);

  const formulas = [];
  for (let i = 0; i < members.length; i++) {
    const row = CONFIG.outputMemberStartRow + i;
    const friendRefs = [];
    const attendanceRefs = [];
    const friendCashbackParts = [];
    const participationFeeParts = [];
    for (let eventIndex = 0; eventIndex < eventCount; eventIndex++) {
      const col = 2 + eventIndex * 2;
      const attendanceRef = columnLetter_(col) + row;
      const friendRef = columnLetter_(col + 1) + row;
      const profitRef = columnLetter_(col + 1) + '$7';
      const feeRef = columnLetter_(col) + '$4';
      attendanceRefs.push('N(AND(' + attendanceRef + '=TRUE,' + profitRef + '="黒"))');
      friendRefs.push(friendRef);
      friendCashbackParts.push('IF(' + profitRef + '="黒",' + friendRef + '*500,0)');
      participationFeeParts.push('IF(AND(' + attendanceRef + '=TRUE,' + profitRef + '="黒"),' + feeRef + ',0)');
    }
    const x500Col = columnLetter_(summaryCol + 1);
    const participationFeeCol = columnLetter_(summaryCol + 3);
    const cbFormula = 'IFERROR(VLOOKUP($A' + row + ',\'' + CONFIG.inputSheetName + '\'!$B$5:$C$1000,2,FALSE),FALSE)';
    formulas.push([
      '=SUM(' + friendRefs.join(',') + ')',
      '=IF(' + cbFormula + ',SUM(' + friendCashbackParts.join(',') + '),0)',
      '=' + attendanceRefs.join('+'),
      '=IF(' + cbFormula + ',SUM(' + participationFeeParts.join(',') + '),0)',
      '=' + x500Col + row + '+' + participationFeeCol + row
    ]);
  }
  sheet.getRange(CONFIG.outputMemberStartRow, summaryCol, members.length, 5).setFormulas(formulas);
  buildCashbackBreakdown_(sheet, summaryCol, members.length, styleSheet);

  sheet.getRange(CONFIG.outputHeaderRow, 1, 1, desiredCols).setWrap(true).setHorizontalAlignment('center').setVerticalAlignment('middle');
  applyProfitColorFormatting_(sheet, eventCount);
}

function applyProfitColorFormatting_(sheet, eventCount) {
  const cfRanges = [];
  const markerRanges = [];
  for (let eventIndex = 0; eventIndex < eventCount; eventIndex++) {
    const col = 2 + eventIndex * 2;
    cfRanges.push(sheet.getRange(7, col));
    markerRanges.push(sheet.getRange(7, col + 1));
  }

  cfRanges.concat(markerRanges).forEach(range => range.setFontColor('#000000'));

  const rules = sheet.getConditionalFormatRules();
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberLessThan(0)
      .setFontColor('#cc0000')
      .setRanges(cfRanges)
      .build()
  );
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenTextEqualTo('赤')
      .setFontColor('#cc0000')
      .setRanges(markerRanges)
      .build()
  );
  sheet.setConditionalFormatRules(rules);
}

function buildCashbackBreakdown_(sheet, summaryCol, memberCount, styleSheet) {
  const memberEndRow = CONFIG.outputMemberStartRow + memberCount - 1;
  const totalRow = memberEndRow + 1;
  const headerRow = totalRow + 2;
  const firstDenominationRow = headerRow + 1;
  const finalRow = firstDenominationRow + 4;
  const cbTotalCol = summaryCol + 4;
  const yenCol = cbTotalCol - 2;
  const countCol = cbTotalCol - 1;
  const subtotalCol = cbTotalCol;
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
  sheet.getRange(firstDenominationRow, subtotalCol, 4, 1).setNumberFormat('#,##0');
  sheet.getRange(finalRow, subtotalCol).setNumberFormat('#,##0');
}

function applyCashbackBreakdownUi_(templateSheet, outputSheet, startCol, endCol, startRow, endRow) {
  const templateHasCashbackUi = templateSheet.getMaxRows() >= 46 && templateSheet.getMaxColumns() >= 8;
  if (!templateHasCashbackUi) return;
  if (startCol > 2) {
    templateSheet.getRange(39, 4, 8, 2)
      .copyFormatToRange(outputSheet, startCol - 2, startCol - 1, startRow, endRow);
  }
  templateSheet.getRange(39, 6, 8, 3)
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
  const parsed = parseNumber_(value);
  return parsed === null ? 0 : parsed;
}

function numberOrNull_(value) {
  return parseNumber_(value);
}

function parseNumber_(value) {
  if (typeof value === 'number' && !isNaN(value)) return value;
  if (value === null || value === undefined || value === '') return null;
  const parsed = Number(String(value).replace(/[^0-9.-]/g, ''));
  return isNaN(parsed) ? null : parsed;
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
