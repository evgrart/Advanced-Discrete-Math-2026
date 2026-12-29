const DM = {
  centralFileId: '',
  plusFileIds: {
    'Артём': '',
    'Рами': '',
    'Немат': ''
  },
  practitioners: ['Артём', 'Рами', 'Немат'],
  common: 'Общий',
  cw: 'CW',
  ranking: 'Рейтинг',
  logs: 'Логи',
  plusLogs: 'Логи',
  cwRequiredSolvedTasks: { 1: 4, 2: 4 },
  practiceCount: 15,
  defaultTaskCount: 30,
  practiceTaskCounts: { 1: 30, 2: 25, 3: 25, 4: 25, 5: 25, 6 : 25},
  practiceCoefficientThresholds: {
    1: { '0.5': 0, '0.8': 10, '1': 20, '1.25': 28},
    2: { '0.5': 0, '0.8': 9, '1': 15, '1.25': 24 },
    3: { '0.5': 0, '0.8': 6, '1': 14, '1.25': 18 },
    4: { '0.5': 0, '0.8': 7, '1': 13, '1.25': 19 },
    5: { '0.5': 0, '0.8': 7, '1': 12, '1.25': 17 },
    6: { '0.5': 0, '0.8': 23, '1': 24, '1.25': 25 },
    7: { '0.5': 0, '0.8': 23, '1': 24, '1.25': 25 },
    8: { '0.5': 0, '0.8': 23, '1': 24, '1.25': 25 },
    9: { '0.5': 0, '0.8': 23, '1': 24, '1.25': 25 },
    10: { '0.5': 0, '0.8': 23, '1': 24, '1.25': 25 },
    11: { '0.5': 0, '0.8': 23, '1': 24, '1.25': 25 },
    12: { '0.5': 0, '0.8': 23, '1': 24, '1.25': 25 },
    13: { '0.5': 0, '0.8': 23, '1': 24, '1.25': 25 },
    14: { '0.5': 0, '0.8': 23, '1': 24, '1.25': 25 },
    15: { '0.5': 0, '0.8': 23, '1': 24, '1.25': 25 }
  },
  studentsPerGroup: 40,
  plusHeaderRow: 3,
  plusFirstRow: 4,
  plusCoefficientCol: 4,
  plusTotalCol: 5,
  taskFirstCol: 6,
  commonFirstRow: 4,
  commonLastRow: 93,
  logFirstRow: 4,
  logMaxRow: 3006,
  timeZone: 'Europe/Moscow'
};

function practiceTaskCount_(practice) {
  const count = practice != null && Object.prototype.hasOwnProperty.call(DM.practiceTaskCounts, practice)
    ? DM.practiceTaskCounts[practice] : DM.defaultTaskCount;
  if (!Number.isInteger(count) || count < 1 || count > 200) {
    throw new Error(`Количество задач${practice == null ? '' : ' практики ' + practice}: укажите целое число от 1 до 200.`);
  }
  return count;
}

function coefficientThresholdsForPractice_(practice, taskCount) {
  const count = taskCount == null ? practiceTaskCount_(practice) : taskCount;
  const configured = practice != null &&
    Object.prototype.hasOwnProperty.call(DM.practiceCoefficientThresholds, practice)
    ? DM.practiceCoefficientThresholds[practice] : null;
  return configured || {
    '0.5': 0,
    '0.8': Math.ceil(count / 2),
    '1': Math.floor(2 * count / 3) + 1,
    '1.25': count
  };
}

function plusLayout_(practitioner, practice) {
  const taskCount = practiceTaskCount_(practice);
  if (practitioner === 'Рами') {
    return {
      presenceCol: 0,
      solvedCol: 2,
      coefficientCol: 3,
      totalCol: 4,
      taskFirstCol: 5,
      taskLastCol: 4 + taskCount
    };
  }
  return {
    presenceCol: 2,
    solvedCol: 3,
    coefficientCol: DM.plusCoefficientCol,
    totalCol: DM.plusTotalCol,
    taskFirstCol: DM.taskFirstCol,
    taskLastCol: DM.taskFirstCol + taskCount - 1
  };
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('DM система')
    .addItem('Синхронизация', 'installDmSystem')
    .addToUi();
}

function installDmSystem() {
  validateConfig_();
  setupTriggers_();
  const central = SpreadsheetApp.openById(getCentralId_());
  const plusFiles = openPlusFiles_();
  setSystemTimeZones_(central, plusFiles);
  syncGroups_(central, plusFiles);
  SpreadsheetApp.getActive().toast('Центральная таблица и три файла практиков настроены.');
}

function setupTriggers_() {
  const ids = [getCentralId_()].concat(DM.practitioners.map(name => DM.plusFileIds[name]));
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === 'handleEdit_') ScriptApp.deleteTrigger(trigger);
  });
  ids.filter(Boolean).forEach(id => {
    ScriptApp.newTrigger('handleEdit_').forSpreadsheet(id).onEdit().create();
  });
}

function handleEdit_(event) {
  if (!event || !event.range || !event.source) return;
  const sourceId = event.source.getId();
  if (sourceId === getCentralId_()) {
    handleCentralEdit_(event);
    return;
  }
  const practitioner = DM.practitioners.find(name => DM.plusFileIds[name] === sourceId);
  if (practitioner) handlePlusEdit_(event, practitioner);
}

function handleCentralEdit_(event) {
  const sheet = event.range.getSheet();
  const row = event.range.getRow();
  const col = event.range.getColumn();
  const central = event.source;

  if (sheet.getName() === DM.common && row >= DM.commonFirstRow && row <= DM.commonLastRow) {
    if (col === 1) {
      const oldName = String(event.oldValue || '').trim();
      const newName = String(sheet.getRange(row, 1).getDisplayValue()).trim();
      if (oldName && !newName) {
        sheet.getRange(row, 1).setValue(oldName);
        central.toast('ФИО нельзя очищать. Укажите новое имя студента.');
        return;
      }
      if (oldName && newName && oldName !== newName) {
        const practitioner = String(sheet.getRange(row, 2).getDisplayValue()).trim();
        const result = renameStudentEverywhere_(central, oldName, newName, practitioner, row);
        if (!result.ok) {
          sheet.getRange(row, 1).setValue(oldName);
          central.toast(result.message);
          return;
        }
      }
      syncGroups_();
      return;
    }
    if (col === 2) appendTransferLog_(central, row, event);
    if (col === 4) appendDepartureLog_(central, row);
    if (col >= 1 && col <= 4) {
      syncGroups_();
      return;
    }
    if (col === 10 || col === 11 || col === 12 || col === 13) {
      refreshCentral_();
      return;
    }
  }

  if (sheet.getName() === DM.cw ||
      (sheet.getName() === DM.logs && row >= DM.logFirstRow && (col === 8 || col === 10))) {
    refreshCentral_();
  }
}

function handlePlusEdit_(event, practitioner) {
  const sheet = event.range.getSheet();
  const cell = event.range;
  const row = cell.getRow();
  const col = cell.getColumn();
  const practiceNo = practiceFromSheet_(sheet);
  if (!practiceNo) return;
  const layout = plusLayout_(practitioner, practiceNo);
  const plusFirst = DM.plusFirstRow;
  const plusLast = plusFirst + DM.studentsPerGroup - 1;

  if (col === 1 && row >= plusFirst && row <= plusLast) {
    const oldName = String(event.oldValue || '').trim();
    const newName = String(cell.getDisplayValue()).trim();
    if (oldName && !newName) {
      cell.setValue(oldName);
      event.source.toast('ФИО нельзя очищать. Укажите новое имя студента.');
      return;
    }
    if (!oldName || !newName || oldName === newName) return;
    const central = SpreadsheetApp.openById(getCentralId_());
    const result = renameStudentEverywhere_(central, oldName, newName, practitioner);
    if (!result.ok) {
      cell.setValue(oldName);
      event.source.toast(result.message);
      return;
    }
    const knownFiles = {};
    knownFiles[practitioner] = event.source;
    syncGroups_(central, knownFiles);
    return;
  }
  if (col < layout.taskFirstCol || col > layout.taskLastCol) return;
  assertPracticeTaskLayout_(sheet, layout, practiceNo);
  cell.clearNote();
  const plusHeader = DM.plusHeaderRow;
  if (row < plusFirst || row > plusLast) return;

  const value = String(cell.getDisplayValue()).trim();
  const oldValue = event.range.getNumRows() === 1 && event.range.getNumColumns() === 1
    ? String(event.oldValue || '').trim() : '';
  const studentName = String(sheet.getRange(row, 1).getDisplayValue()).trim();
  const taskName = String(sheet.getRange(plusHeader, col).getDisplayValue()).trim();
  if (!studentName || !taskName) return;

  const normalizedOldValue = oldPlusValue_(oldValue);
  if (value === '+' && normalizedOldValue !== '+') {
    appendPlusHistory_(event.source, studentName, practiceNo, taskName, 'Поставил');
  } else if (normalizedOldValue === '+' && value !== '+') {
    appendPlusHistory_(event.source, studentName, practiceNo, taskName, 'Убрал');
  }

  const central = SpreadsheetApp.openById(getCentralId_());
  const knownFiles = {};
  knownFiles[practitioner] = event.source;
  const practitionerNo = DM.practitioners.indexOf(practitioner) + 1;

  if (value === '1') {
    removeLogRecord_(central, practitioner, practiceNo, studentName, taskName, true);
    if (oldValue !== '1') {
      const result = appendNormalLog_(central, event.source, sheet, practitionerNo,
        practitioner, practiceNo, studentName, taskName);
      if (!result.ok) {
        cell.setValue(oldValue === '+' ? '+' : '');
        event.source.toast(result.message);
        return;
      }
    }
    refreshCentral_(central, knownFiles);
    return;
  }

  if (value === '-') {
    removeLogRecord_(central, practitioner, practiceNo, studentName, taskName, false);
    if (oldValue !== '-') appendPenaltyLog_(central, practitioner, practiceNo, studentName, taskName);
    refreshCentral_(central, knownFiles);
    return;
  }

  if (value === '' || value === '+') {
    if (oldValue === '1' || oldValue === '-') {
      removeLogRecord_(central, practitioner, practiceNo, studentName, taskName, false);
    }
    refreshCentral_(central, knownFiles);
  }
}

function renameStudentEverywhere_(central, oldName, newName, practitioner, knownRow) {
  const common = central.getSheetByName(DM.common);
  const commonRows = common.getRange(DM.commonFirstRow, 1, DM.commonLastRow - DM.commonFirstRow + 1, 2).getDisplayValues();
  let sourceIndex = -1;
  if (knownRow >= DM.commonFirstRow && knownRow <= DM.commonLastRow) {
    sourceIndex = knownRow - DM.commonFirstRow;
  }
  if (sourceIndex < 0) {
    commonRows.forEach((row, index) => {
      if (sourceIndex < 0 && String(row[0]).trim() === oldName &&
          (!practitioner || String(row[1]).trim() === practitioner)) sourceIndex = index;
    });
  }
  if (sourceIndex < 0) {
    return { ok: false, message: 'Старое ФИО не найдено в центральной таблице.' };
  }
  const duplicate = commonRows.some((row, index) => index !== sourceIndex && String(row[0]).trim() === newName);
  if (duplicate) {
    return { ok: false, message: 'Студент с таким ФИО уже есть в центральной таблице.' };
  }

  common.getRange(DM.commonFirstRow + sourceIndex, 1).setValue(newName);

  const logLastRow = findLastLogRow_(central.getSheetByName(DM.logs));
  if (logLastRow >= DM.logFirstRow) {
    const logs = central.getSheetByName(DM.logs);
    const values = logs.getRange(DM.logFirstRow, 1, logLastRow - DM.logFirstRow + 1, 11).getValues();
    let changed = false;
    values.forEach(row => {
      if (String(row[0]).trim() === oldName) {
        row[0] = newName;
        changed = true;
      }
    });
    if (changed) logs.getRange(DM.logFirstRow, 1, values.length, 11).setValues(values);
  }

  DM.practitioners.forEach(name => {
    const fileId = DM.plusFileIds[name];
    if (!fileId) return;
    const file = SpreadsheetApp.openById(fileId);
    const localLogs = file.getSheetByName(DM.plusLogs);
    if (!localLogs) return;
    const lastRow = localLogs.getLastRow();
    if (lastRow < 2) return;
    const values = localLogs.getRange(2, 1, lastRow - 1, 5).getValues();
    let changed = false;
    values.forEach(row => {
      if (String(row[0]).trim() === oldName) {
        row[0] = newName;
        changed = true;
      }
    });
    if (changed) localLogs.getRange(2, 1, values.length, 5).setValues(values);
  });

  return { ok: true };
}

function appendNormalLog_(central, plusFile, plusSheet, practitionerNo,
                         practitioner, practiceNo, studentName, taskName) {
  if (!isStudentActive_(central, practitioner, studentName)) {
    return { ok: false, message: 'Студент неактивен или уже находится у другого практика.' };
  }

  const logs = central.getSheetByName(DM.logs);
  const lastRow = findLastLogRow_(logs);
  const rows = lastRow >= DM.logFirstRow
    ? logs.getRange(DM.logFirstRow, 1, lastRow - DM.logFirstRow + 1, 9).getDisplayValues() : [];
  let studentExit = 0;
  let pairCount = 0;
  let hasExistingEntry = false;

  rows.forEach(row => {
    if (String(row[0]).trim() !== studentName || !isNormalLogRow_(row)) return;
    if (Number(row[2]) <= practiceNo) studentExit++;
    if (Number(row[2]) === practiceNo) pairCount++;
    if (Number(row[2]) === practiceNo && tasksEqual_(row[3], taskName)) hasExistingEntry = true;
  });

  if (hasExistingEntry) return { ok: true };
  if (pairCount >= 2) return { ok: false, message: 'У студента уже два выхода за эту практику.' };

  const plusFirst = DM.plusFirstRow;
  const studentRow = findStudentRow_(plusSheet, studentName, plusFirst, plusFirst + DM.studentsPerGroup - 1);
  if (!studentRow) return { ok: false, message: 'Студент не найден в файле практика.' };
  const layout = plusLayout_(practitioner);
  const coefficient = Number(plusSheet.getRange(studentRow, layout.coefficientCol).getValue()) || 0.5;
  const exitNo = studentExit + 1;
  const base = ladderPoints_(exitNo);
  const newRow = Math.max(lastRow + 1, DM.logFirstRow);
  logs.getRange(newRow, 1, 1, 11).setValues([[
    studentName, practitioner, practiceNo, taskName, exitNo,
    base, coefficient, '', exitNo > 15 ? 'Дополнительный выход' : 'Назначен', '', new Date()
  ]]);
  logs.getRange(newRow, 8).setFormula(
    `=IF(OR(F${newRow}="",G${newRow}=""),"",F${newRow}*G${newRow}+IF(J${newRow}="",0,J${newRow}))`
  );
  logs.getRange(newRow, 11).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  return { ok: true, message: `Начислено D: ${base * coefficient}` };
}

function appendPlusHistory_(plusFile, studentName, practiceNo, taskName, state) {
  const logs = plusFile.getSheetByName(DM.plusLogs);
  if (!logs) return;
  const lastRow = Math.max(logs.getLastRow() + 1, 2);
  logs.getRange(lastRow, 1, 1, 5).setValues([[
    studentName, practiceNo, taskName, state, new Date()
  ]]);
  logs.getRange(lastRow, 5).setNumberFormat('yyyy-mm-dd hh:mm:ss');
}

function oldPlusValue_(value) {
  return String(value == null ? '' : value).trim().replace(/^'/, '');
}

function appendPenaltyLog_(central, practitioner, practiceNo, studentName, taskName) {
  const logs = central.getSheetByName(DM.logs);
  const newRow = Math.max(findLastLogRow_(logs) + 1, DM.logFirstRow);
  logs.getRange(newRow, 1, 1, 11).setValues([[
    studentName, practitioner, practiceNo, taskName, '', '', '', -2, '', '', new Date()
  ]]);
  logs.getRange(newRow, 11).setNumberFormat('yyyy-mm-dd hh:mm:ss');
}

function removeLogRecord_(central, practitioner, practiceNo, studentName, taskName, onlyPenalty) {
  const logs = central.getSheetByName(DM.logs);
  const lastRow = findLastLogRow_(logs);
  if (lastRow < DM.logFirstRow) return;
  const rows = logs.getRange(DM.logFirstRow, 1, lastRow - DM.logFirstRow + 1, 9).getDisplayValues();
  const ranges = [];
  rows.forEach((row, index) => {
    const penalty = String(row[5]).trim() === '' && String(row[6]).trim() === '' && Number(row[7]) === -2;
    const same = String(row[0]).trim() === studentName &&
      Number(row[2]) === practiceNo &&
      tasksEqual_(row[3], taskName) && (!onlyPenalty || penalty);
    if (same) {
      const sheetRow = DM.logFirstRow + index;
      ranges.push(`A${sheetRow}:K${sheetRow}`);
    }
  });
  if (ranges.length) logs.getRangeList(ranges).clearContent();
}

function appendTransferLog_(central, commonRow, event) {
  if (!event || !event.oldValue || event.range.getNumRows() !== 1 || event.range.getNumColumns() !== 1) return;
  const common = central.getSheetByName(DM.common);
  const student = String(common.getRange(commonRow, 1).getDisplayValue()).trim();
  const next = String(common.getRange(commonRow, 2).getDisplayValue()).trim();
  const previous = String(event.oldValue).trim();
  if (!student || !next || !previous || previous === next) return;
  appendStatusLog_(central, student, next, `переведен из ${previous} в ${next}`);
}

function appendDepartureLog_(central, commonRow) {
  const common = central.getSheetByName(DM.common);
  if (String(common.getRange(commonRow, 4).getDisplayValue()).trim() !== 'Нет') return;
  const student = String(common.getRange(commonRow, 1).getDisplayValue()).trim();
  const practitioner = String(common.getRange(commonRow, 2).getDisplayValue()).trim();
  if (!student || !practitioner || hasStatusLog_(central, student, practitioner, 'ушел на базу')) return;
  appendStatusLog_(central, student, practitioner, 'ушел на базу');
}

function appendStatusLog_(central, student, practitioner, status) {
  const logs = central.getSheetByName(DM.logs);
  const newRow = Math.max(findLastLogRow_(logs) + 1, DM.logFirstRow);
  logs.getRange(newRow, 1, 1, 11).setValues([[
    student, practitioner, '', '', '', '', '', '', status, '', new Date()
  ]]);
  logs.getRange(newRow, 11).setNumberFormat('yyyy-mm-dd hh:mm:ss');
}

function hasStatusLog_(central, student, practitioner, status) {
  const logs = central.getSheetByName(DM.logs);
  const lastRow = findLastLogRow_(logs);
  if (lastRow < DM.logFirstRow) return false;
  return logs.getRange(DM.logFirstRow, 1, lastRow - DM.logFirstRow + 1, 9).getDisplayValues()
    .some(row => String(row[0]).trim() === student && String(row[1]).trim() === practitioner && String(row[8]).trim() === status);
}

function syncTable() {
  validateConfig_();
  syncGroups_();
  SpreadsheetApp.getActive().toast('Центральная таблица синхронизирована.');
}

function applyPracticeTaskCounts() {
  validateConfig_();
  syncGroups_(null, null, true);
  SpreadsheetApp.getActive().toast('Количество задач, коэффициенты и оформление обновлены у всех трёх практиков.');
}

function validatePracticeTaskCounts_() {
  if (!DM.practiceTaskCounts || Array.isArray(DM.practiceTaskCounts) || typeof DM.practiceTaskCounts !== 'object') {
    throw new Error('practiceTaskCounts должен быть объектом, например { 1: 30, 2: 25 }.');
  }
  practiceTaskCount_();
  Object.keys(DM.practiceTaskCounts).forEach(key => {
    const practice = Number(key);
    if (!Number.isInteger(practice) || practice < 1 || practice > DM.practiceCount || String(practice) !== key) {
      throw new Error(`Неверный номер практики в practiceTaskCounts: ${key}. Допустимо 1–${DM.practiceCount}.`);
    }
    practiceTaskCount_(practice);
  });
  validatePracticeCoefficientThresholds_();
}

function validatePracticeCoefficientThresholds_() {
  const configured = DM.practiceCoefficientThresholds;
  if (!configured || Array.isArray(configured) || typeof configured !== 'object') {
    throw new Error('practiceCoefficientThresholds должен быть объектом с границами коэффициентов по практикам.');
  }
  const coefficientKeys = ['0.5', '0.8', '1', '1.25'];
  Object.keys(configured).forEach(key => {
    const practice = Number(key);
    if (!Number.isInteger(practice) || practice < 1 || practice > DM.practiceCount || String(practice) !== key) {
      throw new Error(`Неверный номер практики в practiceCoefficientThresholds: ${key}. Допустимо 1–${DM.practiceCount}.`);
    }
    const thresholds = configured[key];
    if (!thresholds || Array.isArray(thresholds) || typeof thresholds !== 'object') {
      throw new Error(`Практика ${practice}: границы коэффициентов должны быть объектом.`);
    }
    const keys = Object.keys(thresholds);
    if (keys.length !== coefficientKeys.length ||
        keys.some(coefficient => !coefficientKeys.includes(coefficient))) {
      throw new Error(`Практика ${practice}: укажите ровно четыре границы: '0.5', '0.8', '1' и '1.25'.`);
    }
    const values = coefficientKeys.map(coefficient => thresholds[coefficient]);
    if (values.some(value => !Number.isSafeInteger(value) || value < 0)) {
      throw new Error(`Практика ${practice}: каждая граница должна быть неотрицательным целым числом. Порог может превышать количество задач.`);
    }
    if (values[0] !== 0) {
      throw new Error(`Практика ${practice}: коэффициент 0.5 должен начинаться с 0 задач.`);
    }
    if (values.some((value, index) => index > 0 && value < values[index - 1])) {
      throw new Error(`Практика ${practice}: границы должны идти по возрастанию: 0.5, 0.8, 1, 1.25.`);
    }
  });
}

function practiceTaskHeaders_(sheet, layout) {
  const width = sheet.getLastColumn() - layout.taskFirstCol + 1;
  if (width <= 0) return [];
  const headers = sheet.getRange(DM.plusHeaderRow, layout.taskFirstCol, 1, width).getDisplayValues()[0];
  while (headers.length && !String(headers[headers.length - 1]).trim()) headers.pop();
  if (headers.some(value => !String(value).trim())) {
    throw new Error(`На листе «${sheet.getName()}» есть пустой заголовок между задачами. Заполните его перед синхронизацией.`);
  }
  return headers;
}

function assertPracticeTaskLayout_(sheet, layout, practice) {
  const headers = practiceTaskHeaders_(sheet, layout);
  if (headers.length !== practiceTaskCount_(practice)) {
    throw new Error(`Практика ${practice}: количество столбцов не совпадает с конфигом. Выполните «DM система → Синхронизация» в общей таблице.`);
  }
}

function columnLabel_(column) {
  let label = '';
  while (column > 0) {
    column--;
    label = String.fromCharCode(65 + column % 26) + label;
    column = Math.floor(column / 26);
  }
  return label;
}

function plusCountFormulas_(layout, taskCount, practice) {
  const first = columnLabel_(layout.taskFirstCol);
  const last = columnLabel_(layout.taskLastCol);
  const solved = columnLabel_(layout.solvedCol);
  const thresholds = coefficientThresholdsForPractice_(practice, taskCount);
  return Array.from({ length: DM.studentsPerGroup }, (_, offset) => {
    const row = DM.plusFirstRow + offset;
    return [
      `=IF(A${row}="","",COUNTIF(${first}${row}:${last}${row},"+")+COUNTIF(${first}${row}:${last}${row},"1"))`,
      `=IF(A${row}="","",IF(${solved}${row}>=${thresholds['1.25']},1.25,IF(${solved}${row}>=${thresholds['1']},1,IF(${solved}${row}>=${thresholds['0.8']},0.8,0.5))))`
    ];
  });
}

function practiceColumnsHaveData_(sheet, firstColumn, width) {
  if (width <= 0) return false;
  const range = sheet.getRange(DM.plusFirstRow, firstColumn,
    Math.max(DM.studentsPerGroup, sheet.getLastRow() - DM.plusFirstRow + 1), width);
  return range.getValues().some(row => row.some(value => value !== '' && value != null)) ||
    range.getFormulas().some(row => row.some(Boolean));
}

function syncPracticeTaskLayouts_(central, plusFiles, force) {
  validatePracticeTaskCounts_();
  const plans = [];
  DM.practitioners.forEach(practitioner => {
    const file = plusFiles[practitioner];
    if (!file) throw new Error(`Не открыт файл практика ${practitioner}.`);
    for (let practice = 1; practice <= DM.practiceCount; practice++) {
      const sheet = getPlusSheet_(file, practice);
      if (!sheet) throw new Error(`В файле ${practitioner} нет листа «Практика ${practice}».`);
      const layout = plusLayout_(practitioner, practice);
      const headers = practiceTaskHeaders_(sheet, layout);
      const count = practiceTaskCount_(practice);
      const lastStudentRow = DM.plusFirstRow + DM.studentsPerGroup - 1;
      const expectedFormulas = plusCountFormulas_(layout, count, practice)[DM.studentsPerGroup - 1];
      const hasStudentFormulas = sheet.getMaxRows() >= lastStudentRow &&
        sheet.getRange(lastStudentRow, layout.solvedCol, 1, 2).getFormulas()[0]
          .every((formula, index) => formula === expectedFormulas[index]);
      if (headers.length === count && hasStudentFormulas && !force) continue;
      if (!headers.length) throw new Error(`На листе «${sheet.getName()}» у ${practitioner} нет шаблона задач.`);
      const oldLast = layout.taskFirstCol + headers.length - 1;
      if (count < headers.length) {
        if (practiceColumnsHaveData_(sheet, layout.taskLastCol + 1, headers.length - count)) {
          throw new Error(`${practitioner}, практика ${practice}: нельзя уменьшить число задач до ${count} — в убираемых столбцах есть данные. Сначала разберите эти отметки или оставьте прежнее число задач.`);
        }
      } else if (count > headers.length && practiceColumnsHaveData_(sheet, oldLast + 1,
        Math.min(layout.taskLastCol, sheet.getMaxColumns()) - oldLast)) {
        throw new Error(`${practitioner}, практика ${practice}: справа от задач есть данные без заголовков. Разберите их перед добавлением новых задач.`);
      }
      const nextHeaders = Array.from({ length: count }, (_, i) => i < headers.length ? headers[i] : String(i + 1));
      if (nextHeaders.some((value, i) => nextHeaders.slice(0, i).some(other => tasksEqual_(other, value)))) {
        throw new Error(`${practitioner}, практика ${practice}: новые номера совпадут с существующими заголовками задач.`);
      }
      plans.push({ sheet, layout, practice, practitioner, count, headers, nextHeaders, oldLast });
    }
  });
  const shrinking = plans.filter(plan => plan.count < plan.headers.length);
  if (shrinking.length) {
    const logs = central.getSheetByName(DM.logs);
    const last = findLastLogRow_(logs);
    const rows = last >= DM.logFirstRow ? logs.getRange(DM.logFirstRow, 1, last - DM.logFirstRow + 1, 4).getValues() : [];
    shrinking.forEach(plan => {
      const removed = plan.headers.slice(plan.count);
      if (rows.some(row => String(row[0]).trim() && Number(row[2]) === plan.practice && removed.some(task => tasksEqual_(task, row[3])))) {
        throw new Error(`Практика ${plan.practice}: по убираемым задачам есть записи в центральных «Логах». Уменьшение отменено, чтобы сохранить начисления.`);
      }
    });
  }
  plans.forEach(applyPracticeTaskLayout_);
  if (plans.length) SpreadsheetApp.flush();
}

function applyPracticeTaskLayout_(plan) {
  const { sheet, layout, practice, count, headers, nextHeaders, oldLast } = plan;
  const firstRow = DM.plusFirstRow;
  const lastRow = firstRow + DM.studentsPerGroup - 1;
  if (layout.taskLastCol > sheet.getMaxColumns()) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), layout.taskLastCol - sheet.getMaxColumns());
  }
  if (lastRow > sheet.getMaxRows()) {
    sheet.insertRowsAfter(sheet.getMaxRows(), lastRow - sheet.getMaxRows());
  }
  if (count > headers.length) {
    sheet.getRange(DM.plusHeaderRow, oldLast, lastRow - DM.plusHeaderRow + 1, 1)
      .copyFormatToRange(sheet, oldLast + 1, layout.taskLastCol, DM.plusHeaderRow, lastRow);
    sheet.setColumnWidths(oldLast + 1, layout.taskLastCol - oldLast, sheet.getColumnWidth(oldLast));
  } else if (count < headers.length) {
    sheet.getRange(DM.plusHeaderRow, layout.taskLastCol + 1, 1, headers.length - count).clearContent();
    sheet.hideColumns(layout.taskLastCol + 1, headers.length - count);
  }
  sheet.showColumns(layout.taskFirstCol, count);
  sheet.getRange(DM.plusHeaderRow, layout.taskFirstCol, 1, count).setValues([nextHeaders])
    .setBackground('#FFF2CC').setFontColor('#000000').setFontWeight('bold');
  if (DM.studentsPerGroup > 1) {
    const template = sheet.getRange(firstRow, 1, 1, layout.taskLastCol);
    const destination = sheet.getRange(firstRow + 1, 1, DM.studentsPerGroup - 1, layout.taskLastCol);
    destination.breakApart();
    template.copyFormatToRange(sheet, 1, layout.taskLastCol, firstRow + 1, lastRow);
    const validations = template.getDataValidations()[0];
    destination.setDataValidations(Array.from({ length: DM.studentsPerGroup - 1 }, () => validations.slice()));
    sheet.setRowHeights(firstRow + 1, DM.studentsPerGroup - 1, sheet.getRowHeight(firstRow));
  }
  sheet.getRange(firstRow, layout.taskFirstCol, DM.studentsPerGroup, count).setNumberFormat('@');
  sheet.getRange(firstRow, layout.solvedCol, DM.studentsPerGroup, 2).setFormulas(plusCountFormulas_(layout, count, practice));
  refreshPracticeTaskColors_(sheet, layout, Math.max(oldLast, layout.taskLastCol), count, practice);
}

function refreshPracticeTaskColors_(sheet, layout, previousLast, count, practice) {
  const firstRow = DM.plusFirstRow;
  const lastRow = firstRow + DM.studentsPerGroup - 1;
  const first = columnLabel_(layout.taskFirstCol);
  const solved = columnLabel_(layout.solvedCol);
  const name = columnLabel_(1);
  const rules = [];
  sheet.getConditionalFormatRules().forEach(rule => {
    const ranges = rule.getRanges().filter(range =>
      !(range.getColumn() === layout.solvedCol && range.getNumColumns() === 1) &&
      !(range.getColumn() >= layout.taskFirstCol && range.getLastColumn() <= previousLast));
    if (ranges.length) rules.push(rule.copy().setRanges(ranges).build());
  });
  function add(range, formula, background, font) {
    rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(formula)
      .setBackground(background).setFontColor(font).setRanges([range]).build());
  }
  const taskRange = sheet.getRange(firstRow, layout.taskFirstCol, DM.studentsPerGroup, count);
  add(sheet.getRange(DM.plusHeaderRow, layout.taskFirstCol, 1, count), `=COUNTIF(${first}$${firstRow}:${first}$${lastRow},"1")>0`, '#548235', '#FFFFFF');
  add(taskRange, `=${first}${firstRow}="+"`, '#C6E0B4', '#000000');
  add(taskRange, `=${first}${firstRow}="1"`, '#548235', '#FFFFFF');
  add(taskRange, `=${first}${firstRow}="-"`, '#C00000', '#FFFFFF');
  const sRange = sheet.getRange(firstRow, layout.solvedCol, DM.studentsPerGroup, 1);
  const thresholds = coefficientThresholdsForPractice_(practice, count);
  add(sRange, `=AND($${name}${firstRow}<>"",${solved}${firstRow}>=${thresholds['1.25']})`, '#38761D', '#FFFFFF');
  add(sRange, `=AND($${name}${firstRow}<>"",${solved}${firstRow}>=${thresholds['1']},${solved}${firstRow}<${thresholds['1.25']})`, '#70AD47', '#000000');
  add(sRange, `=AND($${name}${firstRow}<>"",${solved}${firstRow}>=${thresholds['0.8']},${solved}${firstRow}<${thresholds['1']})`, '#A9D18E', '#000000');
  add(sRange, `=AND($${name}${firstRow}<>"",${solved}${firstRow}<${thresholds['0.8']})`, '#E2F0D9', '#000000');
  sheet.setConditionalFormatRules(rules);
}

function tierFormula_(row, dBonus = 'K', cwBonus = 'J') {
  const d = `E${row}+IF(${dBonus}${row}="",0,${dBonus}${row})`;
  const cw = `F${row}+IF(${cwBonus}${row}="",0,${cwBonus}${row})`;
  return `=IF(A${row}="","",IF(AND(${d}>=45,${cw}>=22),"S",IF(AND(${d}>=30,${cw}>=14),"A",IF(${d}>=7.5,"B","F"))))`;
}

function applyTierThresholds() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const central = SpreadsheetApp.openById(getCentralId_());
    const common = central.getSheetByName(DM.common);
    const ranking = central.getSheetByName(DM.ranking);
    const first = DM.commonFirstRow;
    const count = DM.commonLastRow - first + 1;
    const names = common.getRange(first, 1, count, 1).getValues();
    const ranked = ranking.getRange(4, 1, count, 1).getValues();
    const indices = new Map();
    names.forEach(([name], index) => {
      const key = String(name).trim();
      if (!key) return;
      if (indices.has(key)) throw new Error('В общем списке повторяется ФИО: ' + key);
      indices.set(key, index);
    });
    const order = ranked.map(([name]) => {
      const key = String(name).trim();
      if (!key) return -1;
      if (!indices.has(key)) throw new Error('ФИО из рейтинга отсутствует в общем списке: ' + key);
      return indices.get(key);
    });
    const tiers = common.getRange(first, 9, count, 1);
    tiers.setFormulas(names.map((_, i) => [tierFormula_(first + i)]));
    SpreadsheetApp.flush();
    const values = tiers.getValues();
    ranking.getRange(4, 5, count, 1).setValues(order.map(i => i < 0 ? [''] : values[i]));
    SpreadsheetApp.flush();
    central.toast('Тиры обновлены в общем списке и рейтинге.');
  } finally {
    lock.releaseLock();
  }
}

function refreshCentral_legacy() {
  const central = SpreadsheetApp.openById(getCentralId_());
  SpreadsheetApp.flush();
  refreshLogCoefficients_(central);
  SpreadsheetApp.flush();
  const common = central.getSheetByName(DM.common);
  for (let row = DM.commonFirstRow; row <= DM.commonLastRow; row++) {
    common.getRange(row, 5).setFormula(
      `=IF(A${row}="","",SUMIF('${DM.logs}'!$A$${DM.logFirstRow}:$A$${DM.logMaxRow},TRIM(A${row}),'${DM.logs}'!$H$${DM.logFirstRow}:$H$${DM.logMaxRow}))`
    );
    common.getRange(row, 6).setFormula(`=IF(A${row}="","",SUMIF('${DM.cw}'!$A:$A,A${row},'${DM.cw}'!$D:$D))`);
    common.getRange(row, 7).setFormula(
      tierFormula_(row, 'I', 'H')
    );
    common.getRange(row, 11).setFormula(
      `=IF(OR(A${row}="",J${row}=""),"",IF(G${row}="B",IF(J${row}="неуд","2F",IF(J${row}="уд","3E",IF(J${row}="хорошо","3D","3D/4C"))),IF(G${row}="A",IF(J${row}="неуд","2F",IF(J${row}="уд","3D",IF(J${row}="хорошо","4C","4B/5A"))),IF(G${row}="S",IF(J${row}="неуд","2F",IF(J${row}="уд","3D",IF(J${row}="хорошо","4B/5A","5A"))),""))))`
    );
  }
  SpreadsheetApp.flush();
  refreshRanking_(central);
  refreshPlusTotals_(central);
}

function cwBlocks_() {
  return [
    { kr: 1, headerRow: 1, firstRow: 3, lastRow: 92 },
    { kr: 2, headerRow: 95, firstRow: 96, lastRow: 185 }
  ];
}

function validateControlWorkSettings_() {
  const thresholds = DM.cwRequiredSolvedTasks;
  if (!thresholds || Array.isArray(thresholds) || typeof thresholds !== 'object' ||
      Object.keys(thresholds).length !== 2 ||
      ![1, 2].every(kr => Number.isInteger(thresholds[kr]) && thresholds[kr] >= 1 && thresholds[kr] <= 6)) {
    throw new Error('cwRequiredSolvedTasks: укажите порог от 1 до 6 задач для каждой КР, например { 1: 4, 2: 4 }.');
  }
}

function applyControlWorkSettings() {
  validateControlWorkSettings_();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const central = SpreadsheetApp.openById(getCentralId_());
    syncControlWorkLayout_(central);
    refreshCentral_(central);
    central.toast('В обеих КР по 6 задач. Пороги зачёта и баллы обновлены.');
  } finally {
    lock.releaseLock();
  }
}

function repairCwHighlights() {
  const central = SpreadsheetApp.openById(getCentralId_());
  const count = clearCwRowFills_(central.getSheetByName(DM.cw), cwBlocks_());
  SpreadsheetApp.flush();
  central.toast(`CW. Исправлено строк — ${count}.`);
  return count;
}

function clearCwRowFills_(sheet, blocks) {
  const greens = new Set(['#c6e0b4', '#d8edd3']);
  const plain = [];
  const attempts = [];
  for (const { firstRow, lastRow } of blocks) {
    const backgrounds = sheet.getRange(firstRow, 1, lastRow - firstRow + 1, 10).getBackgrounds();
    backgrounds.forEach((colors, index) => {
      if (!colors.slice(1).every(color => greens.has(color.toLowerCase()))) return;
      const row = firstRow + index;
      plain.push(`A${row}:B${row}`, `D${row}:J${row}`);
      attempts.push(`C${row}`);
    });
  }
  if (attempts.length) {
    sheet.getRangeList(plain).setBackground(null);
    sheet.getRangeList(attempts).setBackground('#FFF2CC');
  }
  return attempts.length;
}

function syncControlWorkLayout_(central) {
  validateControlWorkSettings_();
  const sheet = central.getSheetByName(DM.cw);
  const blocks = cwBlocks_();
  if (!sheet) throw new Error(`Нет листа «${DM.cw}».`);
  blocks.forEach(block => {
    const header = sheet.getMaxColumns() >= 10
      ? String(sheet.getRange(block.headerRow, 10).getDisplayValue()).trim() : '';
    if (header && header !== '6') {
      throw new Error(`КР-${block.kr}: столбец J занят («${header}»). Освободите его для шестой задачи.`);
    }
  });
  if (sheet.getMaxColumns() < 10) sheet.insertColumnsAfter(sheet.getMaxColumns(), 10 - sheet.getMaxColumns());
  const scoreValidation = SpreadsheetApp.newDataValidation().requireNumberBetween(0, 4).setAllowInvalid(false).build();
  blocks.forEach(block => {
    const { kr, headerRow, firstRow, lastRow } = block;
    if (!String(sheet.getRange(headerRow, 10).getDisplayValue()).trim()) {
      sheet.getRange(headerRow, 9, lastRow - headerRow + 1, 1)
        .copyFormatToRange(sheet, 10, 10, headerRow, lastRow);
      sheet.setColumnWidths(10, 1, sheet.getColumnWidth(9));
    }
    sheet.getRange(headerRow, 10).setValues([['6']]);
    const count = lastRow - firstRow + 1;
    sheet.getRange(firstRow, 5, count, 6).setDataValidations(
      Array.from({ length: count }, () => Array(6).fill(scoreValidation)));
    sheet.getRange(firstRow, 4, count, 1).setFormulas(Array.from({ length: count }, (_, offset) => {
      const row = firstRow + offset;
      return [`=IF(A${row}="","",SUM(E${row}:J${row})*IF(C${row}="",1,1/2^(C${row}-1)))`];
    }));
  });
  clearCwRowFills_(sheet, blocks);
  const rules = [];
  sheet.getConditionalFormatRules().forEach(rule => {
    const ranges = rule.getRanges().filter(range => !blocks.some(block =>
      range.getColumn() === 1 && range.getNumColumns() === 1 &&
      range.getRow() === block.firstRow && range.getNumRows() === block.lastRow - block.firstRow + 1));
    if (ranges.length) rules.push(rule.copy().setRanges(ranges).build());
  });
  blocks.forEach(({ kr, firstRow, lastRow }) => {
    rules.push(SpreadsheetApp.newConditionalFormatRule()
      .whenFormulaSatisfied(`=AND($A${firstRow}<>"",COUNTIF(E${firstRow}:J${firstRow},">=3")>=${DM.cwRequiredSolvedTasks[kr]})`)
      .setBackground('#C6E0B4').setFontColor('#000000')
      .setRanges([sheet.getRange(firstRow, 1, lastRow - firstRow + 1, 1)]).build());
  });
  sheet.setConditionalFormatRules(rules);
}

function krStatusFormula_(row, kr) {
  validateControlWorkSettings_();
  const { firstRow, lastRow } = cwBlocks_().find(block => block.kr === kr);
  const parts = ['E', 'F', 'G', 'H', 'I', 'J'].map(col =>
    `COUNTIFS('${DM.cw}'!$A$${firstRow}:$A$${lastRow},A${row},'${DM.cw}'!$${col}$${firstRow}:$${col}$${lastRow},">=3")`
  );
  return `=IF(A${row}="","",IF(${parts.join('+')}>=${DM.cwRequiredSolvedTasks[kr]},"зачет","незачет"))`;
}

function finalGradeFormula_(row) {
  return `=IF(A${row}="","",IF(AND(G${row}="зачет",H${row}="зачет"),IF(I${row}="F","2F",IF(L${row}="","",SWITCH(I${row}&"|"&L${row},"B|неуд","2F","B|уд","3E","B|хорошо","3D","B|очень хорошо",IF(M${row}="решена","4C","3D"),"A|неуд","2F","A|уд","3D","A|хорошо","4C","A|очень хорошо",IF(M${row}="решена","5A","4B"),"S|неуд","2F","S|уд","3D","S|хорошо","4B","S|очень хорошо","5A",""))),"2F"))`;
}

function refreshCentral_(central, plusFiles, sheetStates) {
  validateControlWorkSettings_();
  central = central || SpreadsheetApp.openById(getCentralId_());
  plusFiles = openPlusFiles_(plusFiles);
  SpreadsheetApp.flush();
  refreshLogCoefficients_(central, plusFiles, sheetStates);
  const common = central.getSheetByName(DM.common);
  const count = DM.commonLastRow - DM.commonFirstRow + 1;
  const mainFormulas = [];
  const gradeFormulas = [];
  for (let row = DM.commonFirstRow; row <= DM.commonLastRow; row++) {
    mainFormulas.push([
      `=IF(A${row}="","",SUMIF('${DM.logs}'!$A$${DM.logFirstRow}:$A$${DM.logMaxRow},TRIM(A${row}),'${DM.logs}'!$H$${DM.logFirstRow}:$H$${DM.logMaxRow}))`,
      `=IF(A${row}="","",SUMIF('${DM.cw}'!$A:$A,A${row},'${DM.cw}'!$D:$D))`,
      krStatusFormula_(row, 1),
      krStatusFormula_(row, 2),
      tierFormula_(row)
    ]);
    gradeFormulas.push([finalGradeFormula_(row)]);
  }
  common.getRange(DM.commonFirstRow, 5, count, 5).setFormulas(mainFormulas);
  common.getRange(DM.commonFirstRow, 14, count, 1).setFormulas(gradeFormulas);
  SpreadsheetApp.flush();
  syncCwVisibility_(central);
  refreshRanking_(central);
  refreshPlusTotals_(central, plusFiles, sheetStates);
}

function refreshRanking_(central) {
  const common = central.getSheetByName(DM.common);
  const ranking = central.getSheetByName(DM.ranking);
  const rows = common.getRange(DM.commonFirstRow, 1, 90, 9).getValues()
    .filter(row => String(row[0]).trim() && isActiveValue_(row[3]))
    .map(row => [row[0], row[1], row[4], row[5], row[8]]);
  rows.sort((a, b) => {
    const total = (toNumber_(b[2]) + toNumber_(b[3])) - (toNumber_(a[2]) + toNumber_(a[3]));
    if (total) return total;
    return String(a[0]).localeCompare(String(b[0]));
  });
  ranking.getRange(4, 1, 90, 8).clearContent();
  if (rows.length) ranking.getRange(4, 1, rows.length, 5).setValues(rows);
}

function syncGroups_(central, plusFiles, forceTaskLayout) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    central = central || SpreadsheetApp.openById(getCentralId_());
    plusFiles = openPlusFiles_(plusFiles);
    const commonRows = central.getSheetByName(DM.common).getRange(DM.commonFirstRow, 1, 90, 4).getDisplayValues();
    const groups = [[], [], []];
    commonRows.forEach(row => {
      const practitionerNo = DM.practitioners.indexOf(String(row[1]).trim());
      const name = String(row[0]).trim();
      if (practitionerNo >= 0 && name) groups[practitionerNo].push({ name, tg: row[2] });
    });
    groups.forEach((group, index) => {
      if (group.length > DM.studentsPerGroup) {
        throw new Error(`${DM.practitioners[index]}: ${group.length} студентов при лимите ${DM.studentsPerGroup}. Увеличьте studentsPerGroup; синхронизация отменена, чтобы не обрезать список.`);
      }
    });
    syncPracticeTaskLayouts_(central, plusFiles, forceTaskLayout);
    syncCwRoster_(central);
    const snapshots = collectSnapshots_(plusFiles);

    DM.practitioners.forEach((practitioner, index) => {
      const file = plusFiles[practitioner];
      if (!file) return;
      const roster = groups[index].slice(0, DM.studentsPerGroup);
      for (let practice = 1; practice <= DM.practiceCount; practice++) {
        const layout = plusLayout_(practitioner, practice);
        const taskCount = practiceTaskCount_(practice);
        const sheet = getPlusSheet_(file, practice);
        if (!sheet) continue;
        const first = DM.plusFirstRow;
        const names = Array.from({ length: DM.studentsPerGroup }, () => ['']);
        const presence = Array.from({ length: DM.studentsPerGroup }, () => ['']);
        const tasks = Array.from(
          { length: DM.studentsPerGroup },
          () => Array(taskCount).fill('')
        );
        roster.forEach((student, offset) => {
          names[offset][0] = student.name;
          const saved = snapshots.byName[student.name] && snapshots.byName[student.name][practice]
            ? snapshots.byName[student.name][practice]
            : snapshots.bySlot[practitioner] && snapshots.bySlot[practitioner][practice]
              ? snapshots.bySlot[practitioner][practice][offset]
              : null;
          if (saved) {
            if (layout.presenceCol) presence[offset][0] = saved.presence;
            const savedTasks = saved.tasks.slice(0, taskCount);
            while (savedTasks.length < taskCount) savedTasks.push('');
            tasks[offset] = savedTasks;
          }
        });
        sheet.getRange(first, 1, DM.studentsPerGroup, 1).setValues(names);
        if (layout.presenceCol) {
          sheet.getRange(first, layout.presenceCol, DM.studentsPerGroup, 1).setValues(presence);
        }
        sheet.getRange(first, layout.taskFirstCol, DM.studentsPerGroup, taskCount).setValues(tasks);
        const state = snapshots.sheets[practitioner][practice];
        state.names = names;
        state.presence = presence;
        state.tasks = tasks;
      }
    });
    clearPlusNotes_(plusFiles);
    reconcilePlusResults_(central, plusFiles, snapshots.sheets);
    syncVisibility_(central, plusFiles, snapshots.sheets);
    refreshCentral_(central, plusFiles, snapshots.sheets);
  } finally {
    lock.releaseLock();
  }
}

function syncCwRoster_(central) {
  syncControlWorkLayout_(central);
  const commonRows = central.getSheetByName(DM.common).getRange(DM.commonFirstRow, 1, 90, 2).getDisplayValues();
  const cw = central.getSheetByName(DM.cw);
  cwBlocks_().forEach(({ firstRow }) => {
    const saved = new Map();
    cw.getRange(firstRow, 1, 90, 10).getValues().forEach(row => {
      const name = String(row[0] == null ? '' : row[0]).trim();
      if (!name) return;
      saved.set(name, { attempt: row[2], scores: row.slice(4, 10) });
    });
    const roster = [];
    const scores = [];
    commonRows.forEach(row => {
      const previous = saved.get(String(row[0]).trim());
      roster.push([row[0], row[1], previous ? previous.attempt : '']);
      scores.push(previous ? previous.scores : ['', '', '', '', '', '']);
    });
    cw.getRange(firstRow, 1, commonRows.length, 3).setValues(roster);
    cw.getRange(firstRow, 5, commonRows.length, 6).setValues(scores);
  });
}

function collectSnapshots_(plusFiles) {
  const snapshots = { byName: {}, bySlot: {}, sheets: {} };
  plusFiles = openPlusFiles_(plusFiles);
  DM.practitioners.forEach(practitioner => {
    const file = plusFiles[practitioner];
    if (!file) return;
    snapshots.sheets[practitioner] = {};
    for (let practice = 1; practice <= DM.practiceCount; practice++) {
      const layout = plusLayout_(practitioner, practice);
      const sheet = getPlusSheet_(file, practice);
      if (!sheet) continue;
      const first = DM.plusFirstRow;
      const block = sheet.getRange(
        DM.plusHeaderRow, 1, DM.studentsPerGroup + 1, layout.taskLastCol
      ).getValues();
      const rows = block.slice(first - DM.plusHeaderRow);
      snapshots.bySlot[practitioner] = snapshots.bySlot[practitioner] || {};
      snapshots.bySlot[practitioner][practice] = [];
      snapshots.sheets[practitioner][practice] = {
        sheet,
        headers: block[0].slice(layout.taskFirstCol - 1, layout.taskLastCol),
        names: rows.map(row => [row[0]]),
        presence: rows.map(row => [layout.presenceCol ? row[layout.presenceCol - 1] : '']),
        tasks: rows.map(row => row.slice(layout.taskFirstCol - 1, layout.taskLastCol))
      };
      rows.forEach(row => {
        const name = String(row[0] == null ? '' : row[0]).trim();
        snapshots.bySlot[practitioner][practice].push({
          presence: layout.presenceCol ? row[layout.presenceCol - 1] : '',
          tasks: row.slice(layout.taskFirstCol - 1, layout.taskLastCol)
        });
        if (!name) return;
        snapshots.byName[name] = snapshots.byName[name] || {};
        snapshots.byName[name][practice] = {
          presence: layout.presenceCol ? row[layout.presenceCol - 1] : '',
          tasks: row.slice(layout.taskFirstCol - 1, layout.taskLastCol)
        };
      });
    }
  });
  return snapshots;
}

function syncPresenceValidation_(sheet, layout, names) {
  if (!layout.presenceCol) return;
  const range = sheet.getRange(DM.plusFirstRow, layout.presenceCol, names.length, 1);
  const existing = range.getDataValidations().map(row => row[0]).find(Boolean);
  const rule = existing || SpreadsheetApp.newDataValidation()
    .requireValueInList(['Да', 'Нет'], true).setAllowInvalid(false).build();
  range.setDataValidations(names.map(row => [String(row[0] == null ? '' : row[0]).trim() ? rule : null]));
}

function syncCwVisibility_(central) {
  const cw = central.getSheetByName(DM.cw);
  if (!cw) return;
  const rows = central.getSheetByName(DM.common)
    .getRange(DM.commonFirstRow, 1, DM.commonLastRow - DM.commonFirstRow + 1, 4).getDisplayValues();
  const active = new Map();
  rows.forEach(row => {
    const name = String(row[0]).trim();
    if (name) active.set(name, isActiveValue_(row[3]));
  });
  cwBlocks_().forEach(({ firstRow, lastRow }) => {
    const count = lastRow - firstRow + 1;
    const names = cw.getRange(firstRow, 1, count, 1).getDisplayValues();
    cw.showRows(firstRow, count);
    let hiddenStart = -1;
    for (let offset = 0; offset <= names.length; offset++) {
      const name = offset < names.length ? String(names[offset][0]).trim() : '';
      const hide = offset < names.length && active.get(name) === false;
      if (hide && hiddenStart < 0) hiddenStart = offset;
      if (!hide && hiddenStart >= 0) {
        cw.hideRows(firstRow + hiddenStart, offset - hiddenStart);
        hiddenStart = -1;
      }
    }
  });
}

function syncVisibility_(central, plusFiles, sheetStates) {
  central = central || SpreadsheetApp.openById(getCentralId_());
  plusFiles = openPlusFiles_(plusFiles);
  const rows = central.getSheetByName(DM.common).getRange(DM.commonFirstRow, 1, 90, 4).getDisplayValues();
  const active = {};
  rows.forEach(row => { if (row[0]) active[String(row[0]).trim()] = isActiveValue_(row[3]); });
  DM.practitioners.forEach(practitioner => {
    const file = plusFiles[practitioner];
    if (!file) return;
    for (let practice = 1; practice <= DM.practiceCount; practice++) {
      const sheet = getPlusSheet_(file, practice);
      if (!sheet) continue;
      const first = DM.plusFirstRow;
      const state = sheetStates && sheetStates[practitioner]
        ? sheetStates[practitioner][practice] : null;
      const names = state
        ? state.names
        : sheet.getRange(first, 1, DM.studentsPerGroup, 1).getDisplayValues();
      syncPresenceValidation_(sheet, plusLayout_(practitioner, practice), names);
      sheet.showRows(first, DM.studentsPerGroup);
      let hiddenStart = -1;
      for (let offset = 0; offset <= names.length; offset++) {
        const name = offset < names.length ? String(names[offset][0]).trim() : '';
        const hide = offset < names.length && name !== '' && active[name] === false;
        if (hide && hiddenStart < 0) hiddenStart = offset;
        if (!hide && hiddenStart >= 0) {
          sheet.hideRows(first + hiddenStart, offset - hiddenStart);
          hiddenStart = -1;
        }
      }
    }
  });
}

function refreshPlusTotals_(central, plusFiles, sheetStates) {
  plusFiles = openPlusFiles_(plusFiles);
  const logs = central.getSheetByName(DM.logs);
  const lastRow = findLastLogRow_(logs);
  const totals = {};
  if (lastRow >= DM.logFirstRow) {
    logs.getRange(DM.logFirstRow, 1, lastRow - DM.logFirstRow + 1, 9).getDisplayValues().forEach(row => {
      const student = String(row[0]).trim();
      const practice = Number(row[2]);
      const points = toNumber_(row[7]);
      if (student && practice && points) totals[student + '|' + practice] = (totals[student + '|' + practice] || 0) + points;
    });
  }
  DM.practitioners.forEach(practitioner => {
    const file = plusFiles[practitioner];
    if (!file) return;
    const layout = plusLayout_(practitioner);
    for (let practice = 1; practice <= DM.practiceCount; practice++) {
      const sheet = getPlusSheet_(file, practice);
      if (!sheet) continue;
      const first = DM.plusFirstRow;
      const state = sheetStates && sheetStates[practitioner]
        ? sheetStates[practitioner][practice] : null;
      const names = state
        ? state.names
        : sheet.getRange(first, 1, DM.studentsPerGroup, 1).getDisplayValues();
      const values = names.map(row => [row[0] ? (totals[row[0].trim() + '|' + practice] || 0) : '']);
      sheet.getRange(first, layout.totalCol, DM.studentsPerGroup, 1).setValues(values);
    }
  });
}

function clearPlusNotes_(plusFiles) {
  plusFiles = openPlusFiles_(plusFiles);
  DM.practitioners.forEach(practitioner => {
    const file = plusFiles[practitioner];
    if (!file) return;
    for (let practice = 1; practice <= DM.practiceCount; practice++) {
      const layout = plusLayout_(practitioner, practice);
      const sheet = getPlusSheet_(file, practice);
      if (!sheet) continue;
      sheet.getRange(DM.plusFirstRow, layout.taskFirstCol,
        DM.studentsPerGroup, layout.taskLastCol - layout.taskFirstCol + 1).clearNote();
    }
  });
}

function isNormalLogRow_(row) {
  const practice = Number(row[2]);
  const status = String(row[8] == null ? '' : row[8]).trim();
  return String(row[0] == null ? '' : row[0]).trim() !== '' &&
    Number.isInteger(practice) && practice > 0 &&
    String(row[3] == null ? '' : row[3]).trim() !== '' &&
    row[5] !== '' && row[5] != null &&
    !['ушел на базу', 'переведен из'].some(prefix => status.indexOf(prefix) === 0);
}

function refreshLogCoefficients_(central, plusFiles, sheetStates) {
  const coefficients = {};
  plusFiles = openPlusFiles_(plusFiles);
  DM.practitioners.forEach(practitioner => {
    const file = plusFiles[practitioner];
    if (!file) return;
    const layout = plusLayout_(practitioner);
    for (let practice = 1; practice <= DM.practiceCount; practice++) {
      const sheet = getPlusSheet_(file, practice);
      if (!sheet) continue;
      const state = sheetStates && sheetStates[practitioner]
        ? sheetStates[practitioner][practice] : null;
      if (state) {
        const values = sheet.getRange(
          DM.plusFirstRow, layout.coefficientCol, DM.studentsPerGroup, 1
        ).getValues();
        state.names.forEach((row, index) => {
          const name = String(row[0] == null ? '' : row[0]).trim();
          if (name) coefficients[name + '|' + practice] = Number(values[index][0]) || 0.5;
        });
      } else {
        sheet.getRange(DM.plusFirstRow, 1, DM.studentsPerGroup, layout.coefficientCol)
          .getValues().forEach(row => {
            const name = String(row[0] == null ? '' : row[0]).trim();
            if (name) coefficients[name + '|' + practice] = Number(row[layout.coefficientCol - 1]) || 0.5;
          });
      }
    }
  });

  const logs = central.getSheetByName(DM.logs);
  const lastRow = findLastLogRow_(logs);
  if (lastRow < DM.logFirstRow) return;
  const count = lastRow - DM.logFirstRow + 1;
  const rows = logs.getRange(DM.logFirstRow, 1, count, 9).getValues();
  const formulas = logs.getRange(DM.logFirstRow, 5, count, 5).getFormulas();
  const calculated = rows.map((row, index) =>
    row.slice(4, 9).map((value, column) => formulas[index][column] || value));
  const ordered = rows.map((row, index) => ({ row, index }))
    .filter(entry => isNormalLogRow_(entry.row))
    .sort((a, b) => Number(a.row[2]) - Number(b.row[2]) || a.index - b.index);
  const exits = new Map();
  ordered.forEach(({ row, index }) => {
    const student = String(row[0]).trim();
    const practice = Number(row[2]);
    const key = student + '|' + practice;
    const exitNo = (exits.get(student) || 0) + 1;
    exits.set(student, exitNo);
    calculated[index][0] = exitNo;
    calculated[index][1] = ladderPoints_(exitNo);
    if (coefficients[key] != null) calculated[index][2] = coefficients[key];
    const targetRow = DM.logFirstRow + index;
    calculated[index][3] =
      `=IF(OR(F${targetRow}="",G${targetRow}=""),"",F${targetRow}*G${targetRow}+IF(J${targetRow}="",0,J${targetRow}))`;
    if (['', 'Назначен', 'Дополнительный выход'].includes(String(row[8]).trim())) {
      calculated[index][4] = exitNo > 15 ? 'Дополнительный выход' : 'Назначен';
    }
  });
  logs.getRange(DM.logFirstRow, 5, count, 5).setValues(calculated);
}

function reconcilePlusResults_(central, plusFiles, sheetStates) {
  plusFiles = openPlusFiles_(plusFiles);
  const logs = central.getSheetByName(DM.logs);
  const markers = {};
  const markerOrder = [];

  DM.practitioners.forEach((practitioner, practitionerIndex) => {
    const file = plusFiles[practitioner];
    if (!file) return;
    for (let practice = 1; practice <= DM.practiceCount; practice++) {
      const layout = plusLayout_(practitioner, practice);
      const sheet = getPlusSheet_(file, practice);
      if (!sheet) continue;
      const state = sheetStates && sheetStates[practitioner]
        ? sheetStates[practitioner][practice] : null;
      let headers;
      let names;
      let taskRows;
      if (state) {
        headers = state.headers;
        names = state.names;
        taskRows = state.tasks;
      } else {
        const block = sheet.getRange(
          DM.plusHeaderRow, 1, DM.studentsPerGroup + 1, layout.taskLastCol
        ).getDisplayValues();
        headers = block[0].slice(layout.taskFirstCol - 1, layout.taskLastCol);
        const rows = block.slice(1);
        names = rows.map(row => [row[0]]);
        taskRows = rows.map(row => row.slice(layout.taskFirstCol - 1, layout.taskLastCol));
      }
      names.forEach((row, studentIndex) => {
        const student = String(row[0]).trim();
        if (!student) return;
        headers.forEach((task, offset) => {
          const value = String(taskRows[studentIndex][offset]).trim();
          if (value !== '1' && value !== '-') return;
          const key = logIdentityKey_(student, practice, task);
          if (markers[key]) return;
          const marker = {
            key,
            kind: value === '1' ? 'normal' : 'penalty',
            file,
            sheet,
            practitionerNo: practitionerIndex + 1,
            practitioner,
            practice,
            student,
            task,
            hasLog: false
          };
          markers[key] = marker;
          markerOrder.push(marker);
        });
      });
    }
  });

  const lastRow = findLastLogRow_(logs);
  const rangesToClear = [];
  if (lastRow >= DM.logFirstRow) {
    logs.getRange(DM.logFirstRow, 1, lastRow - DM.logFirstRow + 1, 9)
      .getDisplayValues().forEach((row, index) => {
        const student = String(row[0]).trim();
        const practice = Number(row[2]);
        const task = String(row[3]).trim();
        const base = String(row[5]).trim();
        const coefficient = String(row[6]).trim();
        const result = toNumber_(row[7]);
        const isPenalty = base === '' && coefficient === '' && result === -2;
        const isNormal = student !== '' && practice > 0 && task !== '' && base !== '';
        if (!isPenalty && !isNormal) return;

        const marker = markers[logIdentityKey_(student, practice, task)];
        const kind = isPenalty ? 'penalty' : 'normal';
        if (marker && marker.kind === kind && !marker.hasLog) {
          marker.hasLog = true;
          return;
        }
        const sheetRow = DM.logFirstRow + index;
        rangesToClear.push(`A${sheetRow}:K${sheetRow}`);
      });
  }
  if (rangesToClear.length) {
    logs.getRangeList(rangesToClear).clearContent();
    SpreadsheetApp.flush();
  }

  markerOrder.forEach(marker => {
    if (marker.hasLog) return;
    if (marker.kind === 'normal') {
      const appendResult = appendNormalLog_(central, marker.file, marker.sheet,
        marker.practitionerNo, marker.practitioner, marker.practice,
        marker.student, marker.task);
      marker.hasLog = appendResult.ok;
      return;
    }
    appendPenaltyLog_(central, marker.practitioner, marker.practice,
      marker.student, marker.task);
    marker.hasLog = true;
  });
}

function practiceFromSheet_(sheet) {
  const match = String(sheet.getName()).match(/^Практика\s+(\d+)$/i);
  if (!match) return 0;
  const practice = Number(match[1]);
  return practice >= 1 && practice <= DM.practiceCount ? practice : 0;
}

function getPlusSheet_(file, practice) {
  return file.getSheetByName(`Практика ${practice}`);
}

function findStudentRow_(sheet, name, first, last) {
  const values = sheet.getRange(first, 1, last - first + 1, 1).getDisplayValues();
  for (let i = 0; i < values.length; i++) if (String(values[i][0]).trim() === name) return first + i;
  return 0;
}

function findLastLogRow_(sheet) {
  const values = sheet.getRange(DM.logFirstRow, 1, DM.logMaxRow - DM.logFirstRow + 1, 1).getDisplayValues();
  let last = DM.logFirstRow - 1;
  values.forEach((row, index) => { if (String(row[0]).trim()) last = DM.logFirstRow + index; });
  return last;
}

function isStudentActive_(central, practitioner, student) {
  const rows = central.getSheetByName(DM.common).getRange(DM.commonFirstRow, 1, 90, 4).getDisplayValues();
  return rows.some(row => String(row[0]).trim() === student && String(row[1]).trim() === practitioner && isActiveValue_(row[3]));
}

function isActiveValue_(value) {
  const text = String(value == null ? '' : value).trim().toLowerCase();
  return !text || (text !== 'нет' && text !== 'no' && text !== 'n');
}

function openPlusFiles_(knownFiles) {
  const files = knownFiles || {};
  DM.practitioners.forEach(practitioner => {
    const fileId = DM.plusFileIds[practitioner];
    if (!files[practitioner] && fileId) {
      files[practitioner] = SpreadsheetApp.openById(fileId);
    }
  });
  return files;
}

function setSystemTimeZones_(central, plusFiles) {
  plusFiles = openPlusFiles_(plusFiles);
  const files = [central].concat(
    DM.practitioners.map(practitioner => plusFiles[practitioner]).filter(Boolean)
  );
  files.forEach(file => {
    if (file.getSpreadsheetTimeZone() !== DM.timeZone) {
      file.setSpreadsheetTimeZone(DM.timeZone);
    }
  });

  const centralLogs = central.getSheetByName(DM.logs);
  if (centralLogs) {
    centralLogs.getRange(
      DM.logFirstRow, 11, DM.logMaxRow - DM.logFirstRow + 1, 1
    ).setNumberFormat('yyyy-mm-dd hh:mm:ss');
  }
  DM.practitioners.forEach(practitioner => {
    const file = plusFiles[practitioner];
    const localLogs = file && file.getSheetByName(DM.plusLogs);
    if (!localLogs || localLogs.getMaxRows() < 2) return;
    localLogs.getRange(2, 5, localLogs.getMaxRows() - 1, 1)
      .setNumberFormat('yyyy-mm-dd hh:mm:ss');
  });
}

function getCentralId_() {
  return DM.centralFileId || SpreadsheetApp.getActive().getId();
}

function validateConfig_() {
  validateControlWorkSettings_();
  validatePracticeTaskCounts_();
  const missing = [];
  if (!DM.centralFileId) missing.push('centralFileId');
  DM.practitioners.forEach(name => {
    if (!DM.plusFileIds[name]) missing.push(`plusFileIds[${name}]`);
  });
  if (missing.length) {
    throw new Error(
      'Заполните ID четырёх сконвертированных Google-таблиц в начале Code.gs: ' +
      missing.join(', ')
    );
  }
}

function ladderPoints_(exitNo) {
  if (exitNo <= 3) return 6;
  if (exitNo <= 6) return 5;
  if (exitNo <= 9) return 4;
  if (exitNo <= 12) return 3;
  if (exitNo <= 15) return 2;
  return 0;
}

function tasksEqual_(left, right) {
  const a = String(left == null ? '' : left).trim();
  const b = String(right == null ? '' : right).trim();
  if (a === b) return true;
  const na = Number(a.replace(',', '.'));
  const nb = Number(b.replace(',', '.'));
  return a !== '' && b !== '' && !isNaN(na) && !isNaN(nb) && na === nb;
}

function logIdentityKey_(student, practice, task) {
  const taskText = String(task == null ? '' : task).trim();
  const taskNumber = Number(taskText.replace(',', '.'));
  const normalizedTask = taskText !== '' && !isNaN(taskNumber)
    ? String(taskNumber) : taskText;
  return [
    String(student == null ? '' : student).trim(),
    Number(practice) || String(practice == null ? '' : practice).trim(),
    normalizedTask
  ].join('|');
}

function toNumber_(value) {
  const n = Number(String(value == null ? '' : value).replace(',', '.'));
  return isNaN(n) ? 0 : n;
}
