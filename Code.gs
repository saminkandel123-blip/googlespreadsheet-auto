/**
 * Google Sheets progress-sheet automation.
 *
 * This source contains no spreadsheet ID or user data. Install it as a
 * container-bound Apps Script project in the spreadsheet where it will run.
 */
const CFG = {
  settings: '設定',
  startRow: 3,
  maxRow: 300,

  teacherCol: 12,     // L 講師名
  studentCol: 13,     // M 生徒名
  subjectCol: 14,     // N 科目
  sheetNameCol: 15,   // O シート名
  startMonthCol: 16,  // P 開始月
  gidCol: 17,         // Q gid
  linkCol: 18,        // R リンク
  statusCol: 19,      // S 作成状況
  memoCol: 20         // T メモ・エラー
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('進捗管理')
    .addItem('未作成シートを作成', 'syncPendingSheets')
    .addItem('設定表の数式を修復', 'fixAllSettingFormulas')
    .addSeparator()
    .addItem('自動作成トリガーを設定', 'setupAutoCreateTrigger')
    .addItem('自動作成トリガーを削除', 'deleteAutoCreateTrigger')
    .addToUi();
}

function setupAutoCreateTrigger() {
  const ss = SpreadsheetApp.getActive();
  deleteAutoCreateTrigger_();

  ScriptApp.newTrigger('autoCreateOnEdit')
    .forSpreadsheet(ss)
    .onEdit()
    .create();
}

function deleteAutoCreateTrigger() {
  deleteAutoCreateTrigger_();
}

function deleteAutoCreateTrigger_() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'autoCreateOnEdit') {
      ScriptApp.deleteTrigger(t);
    }
  });
}

function autoCreateOnEdit(e) {
  if (!e || !e.range) return;

  const editedSheet = e.range.getSheet();
  if (editedSheet.getName() !== CFG.settings) return;

  const startRow = e.range.getRow();
  const endRow = startRow + e.range.getNumRows() - 1;
  const startCol = e.range.getColumn();
  const endCol = startCol + e.range.getNumColumns() - 1;

  if (endRow < CFG.startRow || startRow > CFG.maxRow) return;
  if (endCol < CFG.teacherCol || startCol > CFG.subjectCol) return;

  for (let r = Math.max(startRow, CFG.startRow); r <= Math.min(endRow, CFG.maxRow); r++) {
    const requiredValues = editedSheet
      .getRange(r, CFG.teacherCol, 1, CFG.subjectCol - CFG.teacherCol + 1)
      .getDisplayValues()[0];

    const teacher = clean_(requiredValues[0]);
    const student = clean_(requiredValues[1]);
    const subject = clean_(requiredValues[2]);

    if (!teacher || !student || !subject) continue;

    syncOneRow_(r);
  }
}

function syncPendingSheets() {
  const lock = LockService.getDocumentLock();

  try {
    lock.waitLock(30000);

    const ss = SpreadsheetApp.getActive();
    const settings = ss.getSheetByName(CFG.settings);

    if (!settings) {
      throw new Error('設定シートが見つかりません。');
    }

    extendSettingFormulas_(settings);

    const lastRow = getLastSettingRow_(settings);
    if (lastRow < CFG.startRow) return [];

    const rowCount = lastRow - CFG.startRow + 1;
    const values = settings
      .getRange(CFG.startRow, CFG.teacherCol, rowCount, CFG.memoCol - CFG.teacherCol + 1)
      .getDisplayValues();

    const created = [];
    const sheetMap = getSheetMap_(ss);
    const settingNameRows = buildSettingNameRows_(values);

    values.forEach((row, i) => {
      const rowNum = CFG.startRow + i;
      const result = syncRowCore_(ss, settings, sheetMap, rowNum, row, settingNameRows);

      if (result && result.created) {
        created.push(result.sheetName);
      }
    });

    SpreadsheetApp.flush();
    settings.hideColumns(CFG.gidCol);

    if (created.length > 0) {
      SpreadsheetApp.getUi().alert(`${created.length}件のシートを作成しました。`);
    } else {
      SpreadsheetApp.getUi().alert('新しく作成するシートはありませんでした。');
    }

    return created;

  } finally {
    try {
      lock.releaseLock();
    } catch (e) {}
  }
}

function syncOneRow_(rowNum) {
  const lock = LockService.getDocumentLock();

  try {
    lock.waitLock(5000);

    const ss = SpreadsheetApp.getActive();
    const settings = ss.getSheetByName(CFG.settings);
    if (!settings) return;

    setSettingFormulasOneRow_(settings, rowNum);

    const row = settings
      .getRange(rowNum, CFG.teacherCol, 1, CFG.memoCol - CFG.teacherCol + 1)
      .getDisplayValues()[0];

    syncRowCore_(ss, settings, null, rowNum, row);
    SpreadsheetApp.flush();

  } catch (err) {
    const ss = SpreadsheetApp.getActive();
    const settings = ss.getSheetByName(CFG.settings);

    if (settings) {
      settings.getRange(rowNum, CFG.memoCol).setValue(`エラー: ${err.message}`);
    }
  } finally {
    try {
      lock.releaseLock();
    } catch (e) {}
  }
}

function syncRowCore_(ss, settings, sheetMap, rowNum, row, settingNameRows) {
  const teacher = clean_(row[0]);
  const student = clean_(row[1]);
  const subject = clean_(row[2]);
  const sheetNameFromFormula = clean_(row[3]);
  const sheetName = sheetNameFromFormula || makeSheetName_(student, subject);
  const memoCell = settings.getRange(rowNum, CFG.memoCol);

  // 完全な空行だけGIDを消す
  if (!teacher && !student && !subject) {
    settings.getRange(rowNum, CFG.gidCol).clearContent();
    memoCell.clearContent();
    return null;
  }

  // ここから下は、既存GIDを消さない
  if (!teacher) {
    memoCell.setValue('講師名が未入力です。');
    return null;
  }

  if (!student) {
    memoCell.setValue('生徒名が未入力です。');
    return null;
  }

  if (!subject) {
    memoCell.setValue('科目が未入力です。');
    return null;
  }

  if (!sheetName) {
    memoCell.setValue('シート名を作成できません。');
    return null;
  }

  assertUniqueSettingRow_(settings, rowNum, sheetName, settingNameRows);

  let target = sheetMap ? sheetMap.get(sheetName) : ss.getSheetByName(sheetName);
  let created = false;
  let moveWarning = '';

  if (!target) {
    const existing = ss.getSheetByName(sheetName);

    if (existing) {
      target = existing;
      if (sheetMap) {
        sheetMap.set(sheetName, target);
      }
    } else {
      const template = getTemplateBySubject_(ss, subject);

      if (!template) {
        memoCell.setValue(`テンプレートが見つかりません: テンプレート_${subject}`);
        return null;
      }

      let copied = null;

      try {
        copied = template.copyTo(ss);
      } catch (err) {
        memoCell.setValue(`シートコピーに失敗しました: ${err.message}`);
        return null;
      }

      try {
        copied.setName(sheetName);
      } catch (err) {
        if (copied && copied.getName().startsWith('Copy of ')) {
          ss.deleteSheet(copied);
        }

        memoCell.setValue(`シート名変更に失敗しました: ${err.message}`);
        return null;
      }

      target = copied;
      if (sheetMap) {
        sheetMap.set(sheetName, target);
      }
      created = true;
    }
  }

  if (target.isSheetHidden()) {
    target.showSheet();
  }

  // ここで必ずGIDを入れ直す
  settings.getRange(rowNum, CFG.gidCol).setValue(String(target.getSheetId()));

  if (created) {
    try {
      ss.setActiveSheet(target);
      ss.moveActiveSheet(settings.getIndex() + 1);
    } catch (err) {
      moveWarning = `シート作成済み。タブ移動のみ警告: ${err.message}`;
    }
  }

  try {
    if (created) {
      setSubjectHeader_(target, student, subject, teacher);
      setupMonthsAndWeeks_(target, rowNum);
      memoCell.setValue(moveWarning || '新規作成しました。');
    } else {
      setSubjectHeader_(target, student, subject, teacher);
      memoCell.setValue('既存シートを更新しました。');
    }
  } catch (err) {
    memoCell.setValue(`シート作成済み。整形のみ警告: ${err.message}`);
  }

  return { created, sheetName };
}

function assertUniqueSettingRow_(settings, rowNum, sheetName, settingNameRows) {
  const duplicates = settingNameRows
    ? (settingNameRows.get(sheetName) || []).filter(r => r !== rowNum)
    : findDuplicateSettingRows_(settings, rowNum, sheetName);

  if (duplicates.length > 0) {
    throw new Error(`設定表でシート名が重複しています: ${sheetName} / 行 ${duplicates.join(', ')}`);
  }
}

function buildSettingNameRows_(rows) {
  const map = new Map();

  rows.forEach((row, i) => {
    const name = clean_(row[3]);
    if (!name) return;

    const rowNum = CFG.startRow + i;
    if (!map.has(name)) map.set(name, []);
    map.get(name).push(rowNum);
  });

  return map;
}

function findDuplicateSettingRows_(settings, rowNum, sheetName) {
  const lastRow = Math.max(getLastSettingRow_(settings), rowNum);
  const rowCount = lastRow - CFG.startRow + 1;

  if (rowCount <= 0) return [];

  const values = settings
    .getRange(CFG.startRow, CFG.sheetNameCol, rowCount, 1)
    .getDisplayValues()
    .flat();

  const duplicates = [];

  values.forEach((name, i) => {
    const r = CFG.startRow + i;
    if (clean_(name) === sheetName && r !== rowNum) duplicates.push(r);
  });

  return duplicates;
}

function getTemplateBySubject_(ss, subject) {
  return ss.getSheetByName(`テンプレート_${subject}`);
}

function extendSettingFormulas_(settings) {
  const rowCount = CFG.maxRow - CFG.startRow + 1;
  const formulas = Array.from({ length: rowCount }, (_, i) => settingFormulasForRow_(CFG.startRow + i));

  settings.getRange(CFG.startRow, CFG.sheetNameCol, rowCount, 1).setFormulas(formulas.map(row => [row.sheetName]));
  settings.getRange(CFG.startRow, CFG.linkCol, rowCount, 1).setFormulas(formulas.map(row => [row.link]));
  settings.getRange(CFG.startRow, CFG.statusCol, rowCount, 1).setFormulas(formulas.map(row => [row.status]));
}

function setSettingFormulasOneRow_(settings, r) {
  const formulas = settingFormulasForRow_(r);

  settings.getRange(r, CFG.sheetNameCol).setFormula(formulas.sheetName);
  settings.getRange(r, CFG.linkCol).setFormula(formulas.link);
  settings.getRange(r, CFG.statusCol).setFormula(formulas.status);
}

function settingFormulasForRow_(r) {
  return {
    sheetName: `=IF(AND($M${r}<>"",$N${r}<>""),$M${r}&"_"&$N${r},"")`,
    link: `=IF($O${r}="","",IFERROR(HYPERLINK("#gid="&IF($Q${r}<>"",$Q${r},INDEX(FILTER($Q$3:$Q$300,$O$3:$O$300=$O${r},$Q$3:$Q$300<>""),1))&"&range=C1","開く"),""))`,
    status: `=IF(OR($L${r}="",$M${r}="",$N${r}="",$O${r}=""),"",IF(OR($Q${r}<>"",COUNTIFS($O$3:$O$300,$O${r},$Q$3:$Q$300,"<>")>0,IFERROR(ROW(INDIRECT("'"&$O${r}&"'!A1"))>0,FALSE)),"作成済み","未作成"))`
  };
}

function safeBreakApart_(sheet, a1) {
  const range = sheet.getRange(a1);
  range.getMergedRanges().forEach(r => r.breakApart());
}

function setupMonthsAndWeeks_(sheet, settingRow) {
  ensureMinimumRows_(sheet, 51);

  sheet.getRange('A4:A51').breakApart();
  sheet.getRange('A4:A51').clearContent();

  for (let i = 0; i < 12; i++) {
    const startRow = 4 + i * 4;

    sheet.getRange(startRow, 1, 4, 1)
      .merge()
      .setFormula(monthFormula_(settingRow, i));
  }
}

function setSubjectHeader_(sheet, student, subject, teacher) {
  const title = `${student}　${subject}`;

  safeBreakApart_(sheet, 'A1:Q1');

  sheet.getRange('D1:Q1')
    .merge()
    .setValue(title)
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle');

  sheet.getRange('D2').setValue(teacher);
  sheet.getRange('H2').setValue(subject);
}

function ensureMinimumRows_(sheet, rows) {
  const currentRows = sheet.getMaxRows();

  if (currentRows < rows) {
    sheet.insertRowsAfter(currentRows, rows - currentRows);
  }
}

function monthFormula_(settingRow, offset) {
  return `=TEXT(DATE(2000,MOD(IF('設定'!$P$${settingRow}="",VALUE(SUBSTITUTE('設定'!$B$8,"月","")),VALUE(SUBSTITUTE('設定'!$P$${settingRow},"月","")))+${offset}-1,12)+1,1),"m月")`;
}

function getSheetMap_(ss) {
  const map = new Map();

  ss.getSheets().forEach(sheet => {
    map.set(sheet.getName(), sheet);
  });

  return map;
}

function getLastSettingRow_(settings) {
  const values = settings
    .getRange(CFG.startRow, CFG.studentCol, CFG.maxRow - CFG.startRow + 1, 2)
    .getDisplayValues();

  for (let i = values.length - 1; i >= 0; i--) {
    const student = clean_(values[i][0]);
    const subject = clean_(values[i][1]);

    if (student || subject) {
      return CFG.startRow + i;
    }
  }

  return CFG.startRow - 1;
}

function makeSheetName_(student, subject) {
  return `${student}_${subject}`
    .replace(/[\\/?*[\]:]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function clean_(value) {
  return String(value || '').trim();
}

function fixAllSettingFormulas() {
  const ss = SpreadsheetApp.getActive();
  const settings = ss.getSheetByName(CFG.settings);

  if (!settings) {
    SpreadsheetApp.getUi().alert('設定シートが見つかりません。');
    return;
  }

  extendSettingFormulas_(settings);
  SpreadsheetApp.flush();

  settings.hideColumns(CFG.gidCol);

  SpreadsheetApp.getUi().alert('O列・R列・S列の数式をすべて修復しました。');
}
