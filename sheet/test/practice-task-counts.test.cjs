const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const test = require('node:test');

class Range {
  constructor(sheet, row, column, height = 1, width = 1) {
    assert.ok(row > 0 && column > 0 && height > 0 && width > 0);
    assert.ok(column + width - 1 <= sheet.maxColumns, 'read beyond grid');
    Object.assign(this, { sheet, row, column, height, width });
  }
  getValues() {
    return Array.from({ length: this.height }, (_, y) =>
      Array.from({ length: this.width }, (_, x) => this.sheet.data[this.row + y - 1]?.[this.column + x - 1] ?? ''));
  }
  getDisplayValues() { return this.getValues().map(row => row.map(String)); }
  getBackgrounds() {
    return Array.from({ length: this.height }, (_, y) =>
      Array.from({ length: this.width }, (_, x) =>
        this.sheet.fills.get(`${this.row + y}:${this.column + x}`) || '#ffffff'));
  }
  getFormulas() {
    return Array.from({ length: this.height }, (_, y) =>
      Array.from({ length: this.width }, (_, x) => this.sheet.formulas.get(`${this.row + y}:${this.column + x}`) || ''));
  }
  setValues(values) {
    assert.equal(values.length, this.height);
    values.forEach((row, y) => {
      assert.equal(row.length, this.width);
      row.forEach((value, x) => {
        this.sheet.put(this.row + y, this.column + x, value);
        this.sheet.formulas.delete(`${this.row + y}:${this.column + x}`);
      });
    });
    this.sheet.writes++;
    return this;
  }
  setFormulas(values) {
    assert.equal(values.length, this.height);
    values.forEach((row, y) => {
      assert.equal(row.length, this.width);
      row.forEach((value, x) => this.sheet.formulas.set(`${this.row + y}:${this.column + x}`, value));
    });
    this.sheet.writes++;
    return this;
  }
  clearContent() { return this.setValues(this.getValues().map(row => row.map(() => ''))); }
  getColumn() { return this.column; }
  getLastColumn() { return this.column + this.width - 1; }
  getNumColumns() { return this.width; }
  getRow() { return this.row; }
  getNumRows() { return this.height; }
  getSheet() { return this.sheet; }
  getDisplayValue() { return this.getDisplayValues()[0][0]; }
  getValue() { return this.getValues()[0][0]; }
  setFormula(value) { return this.setFormulas([[value]]); }
  clearNote() { return this; }
  breakApart() { this.sheet.unmerged = true; return this; }
  getDataValidations() {
    return Array.from({ length: this.height }, (_, i) => Array(this.width).fill(this.sheet.validations.get(this.row + i)));
  }
  setDataValidations(rows) {
    assert.equal(rows.length, this.height);
    rows.forEach((row, index) => {
      assert.equal(row.length, this.width);
      this.sheet.validations.set(this.row + index, row[0]);
    });
    return this;
  }
  setNumberFormat() { return this; }
  setBackground() { return this; }
  setFontColor() { return this; }
  setFontWeight() { return this; }
  copyFormatToRange(sheet, from, to, firstRow, lastRow) {
    sheet.copiedFormat = [from, to];
    for (let row = firstRow; row <= lastRow; row++) sheet.formattedRows.add(row);
    return this;
  }
}

class Sheet {
  constructor(name, maxColumns = 35) {
    Object.assign(this, { name, maxColumns, data: [], formulas: new Map(), rules: [], hidden: new Set(), writes: 0 });
    this.maxRows = 40;
    this.fills = new Map();
    this.validations = new Map([[4, 'Да,Нет']]);
    this.formattedRows = new Set();
    this.hiddenRows = new Set();
  }
  put(row, col, value) {
    if (!this.data[row - 1]) this.data[row - 1] = [];
    this.data[row - 1][col - 1] = value;
  }
  getRange(...args) { return new Range(this, ...args); }
  getRangeList(addresses) {
    return { setBackground: color => {
      for (const address of addresses) {
        const [, start, row, end, last] = /^([A-J])(\d+)(?::([A-J])(\d+))?$/.exec(address);
        assert.equal(last || row, row);
        for (let col = start.charCodeAt(0); col <= (end || start).charCodeAt(0); col++) {
          this.fills.set(`${row}:${col - 64}`, color);
        }
      }
    } };
  }
  getName() { return this.name; }
  getLastRow() { return Math.max(5, this.data.length); }
  getLastColumn() {
    return Math.max(1, ...this.data.filter(Boolean).map(row => row.reduce((last, value, i) => value !== '' && value != null ? i + 1 : last, 0)));
  }
  getMaxColumns() { return this.maxColumns; }
  getMaxRows() { return this.maxRows; }
  insertRowsAfter(after, count) { assert.equal(after, this.maxRows); this.maxRows += count; }
  getRowHeight() { return 24; }
  setRowHeights(first, count, height) { this.rowHeights = [first, count, height]; }
  insertColumnsAfter(after, number) { assert.equal(after, this.maxColumns); this.maxColumns += number; this.writes++; }
  getColumnWidth() { return 80; }
  setColumnWidths() {}
  hideColumns(first, count) { for (let i = first; i < first + count; i++) this.hidden.add(i); }
  showColumns(first, count) { for (let i = first; i < first + count; i++) this.hidden.delete(i); }
  getConditionalFormatRules() { return this.rules; }
  setConditionalFormatRules(rules) { this.rules = rules; }
  showRows(first, count) { for (let row = first; row < first + count; row++) this.hiddenRows.delete(row); }
  hideRows(first, count) { for (let row = first; row < first + count; row++) this.hiddenRows.add(row); }
}

function ruleBuilder() {
  return {
    whenFormulaSatisfied(formula) { this.formula = formula; return this; },
    setRanges(ranges) { this.ranges = ranges; return this; },
    setBackground() { return this; }, setFontColor() { return this; },
    build() {
      const { ranges, formula } = this;
      return { formula, getRanges: () => ranges, copy: () => ruleBuilder().whenFormulaSatisfied(formula).setRanges(ranges) };
    }
  };
}

function setup() {
  const context = vm.createContext({
    SpreadsheetApp: {
      newConditionalFormatRule: ruleBuilder, flush() {},
      newDataValidation: () => ({
        requireNumberBetween(min, max) { this.min = min; this.max = max; return this; },
        requireValueInList(values, show) { this.values = values; this.show = show; return this; },
        setAllowInvalid(value) { this.allowInvalid = value; return this; },
        build() { return { values: this.values, show: this.show, min: this.min, max: this.max, allowInvalid: this.allowInvalid }; }
      })
    },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) }
  });
  vm.runInContext(fs.readFileSync(path.join(__dirname, '../Code.gs'), 'utf8'), context);
  const dm = vm.runInContext('DM', context);
  Object.assign(dm, { practiceCount: 3, studentsPerGroup: 2, commonLastRow: 5, logMaxRow: 20 });
  dm.practiceTaskCounts = Object.fromEntries(Object.entries(dm.practiceTaskCounts).filter(([key]) => Number(key) <= dm.practiceCount));
  dm.practiceCoefficientThresholds = {};
  const plusFiles = {};
  for (const practitioner of dm.practitioners) {
    const first = practitioner === 'Рами' ? 5 : 6;
    const sheets = {};
    for (let practice = 1; practice <= dm.practiceCount; practice++) {
      const sheet = new Sheet(`Практика ${practice}`, first + 29);
      for (let n = 1; n <= 30; n++) sheet.put(3, first + n - 1, n);
      sheet.put(4, 1, 'Студент'); sheet.put(5, 1, 'Второй');
      const solvedCol = practitioner === 'Рами' ? 2 : 3;
      const initialFormulas = context.plusCountFormulas_(context.plusLayout_(practitioner), 30)[1];
      sheet.formulas.set(`5:${solvedCol}`, initialFormulas[0]);
      sheet.formulas.set(`5:${solvedCol + 1}`, initialFormulas[1]);
      sheets[sheet.name] = sheet;
    }
    plusFiles[practitioner] = { getSheetByName: name => sheets[name] || null };
  }
  const logs = new Sheet('Логи', 11);
  const central = { getSheetByName: name => name === 'Логи' ? logs : null };
  return { context, dm, plusFiles, central, logs,
    sheet: (name, practice) => plusFiles[name].getSheetByName(`Практика ${practice}`) };
}

test('late practice 2 exit renumbers Roman by series and preserves log identity and adjustments', () => {
  const { context: c, logs, central, plusFiles, sheet } = setup();
  const name = 'Крылов Роман Рустамович';
  for (let practice = 1; practice <= 3; practice++) {
    sheet('Артём', practice).put(4, 1, name);
    sheet('Артём', practice).put(4, 4, practice === 3 ? 0.5 : 1);
  }
  const original = [1, 2, 3, 2].map((practice, i) => [
    name, 'Артём', practice, i + 1, i + 1, i === 3 ? 5 : 6,
    practice === 3 ? 0.5 : 1, 0, 'Назначен', i === 0 ? 0.25 : '', new Date(2026, 8, i + 1)
  ]);
  logs.getRange(4, 1, 4, 11).setValues(original);
  c.refreshLogCoefficients_(central, plusFiles);
  const result = logs.getRange(4, 1, 4, 11).getValues();
  assert.deepEqual(result.map(row => row[4]), [1, 2, 4, 3]);
  assert.deepEqual(result.map(row => row[5]), [6, 6, 5, 6]);
  assert.equal(result.filter(row => row[2] === 2).reduce((n, row) => n + row[5] * row[6], 0), 12);
  assert.equal(result[2][5] * result[2][6], 2.5);
  result.forEach((row, i) => {
    assert.deepEqual(row.slice(0, 4), original[i].slice(0, 4));
    assert.deepEqual(row.slice(9), original[i].slice(9));
    assert.match(row[7], new RegExp(`F${i + 4}\\*G${i + 4}`));
    assert.ok(row[7].includes(`IF(J${i + 4}="",0,J${i + 4})`));
  });
  c.refreshLogCoefficients_(central, plusFiles);
  assert.deepEqual(logs.getRange(4, 1, 4, 11).getValues(), result);
  logs.getRange(4, 1, 1, 11).clearContent();
  c.refreshLogCoefficients_(central, plusFiles);
  assert.deepEqual(logs.getRange(5, 5, 3, 2).getValues(), [[1, 6], [3, 6], [2, 6]]);
});

test('series ordering is numeric, independent per student and excludes penalties and status rows', () => {
  const { context: c, logs, central, plusFiles } = setup();
  const rows = [
    ['Ушедший', 'Рами', '10', 2, 1, 6, 0.8, 4.8, 'Особая отметка', 2, 'date'],
    ['Ушедший', 'Артём', 2, 1, 2, 6, 1, 6, 'Назначен', '', 'date'],
    ['Другой', 'Немат', 1, 1, 9, 4, 0.5, 2, 'Назначен', '', 'date'],
    ['Ушедший', 'Рами', 1, 3, '', '', '', -2, '', '', 'date'],
    ['Ушедший', 'Рами', '', '', '', '', '', '', 'переведен из Артём в Рами', '', 'date'],
    ['Ушедший', 'Рами', '', '', '', '', '', '', 'ушел на базу', '', 'date'],
    Array(11).fill(''),
    ['Ушедший', 'Рами', 10, 3, 3, 6, 0.8, 4.8, 'Назначен', '', 'date']
  ];
  logs.getRange(4, 1, rows.length, 11).setValues(rows);
  logs.getRange(7, 8).setFormula('=-2');
  c.refreshLogCoefficients_(central, plusFiles);
  const result = logs.getRange(4, 1, rows.length, 11).getValues();
  assert.deepEqual(result.map(row => row[4]), [2, 1, 1, '', '', '', '', 3]);
  assert.equal(result[0][6], 0.8, 'retain coefficient for student absent from current rosters');
  assert.equal(result[0][8], 'Особая отметка');
  assert.equal(result[3][7], '=-2');
  for (const index of [4, 5, 6]) assert.deepEqual(result[index], rows[index]);
});

test('reindexing covers the whole ladder including zero-base exits and removal at exit 15', () => {
  const { context: c, dm, logs, central, plusFiles } = setup();
  dm.logMaxRow = 30;
  const rows = Array.from({ length: 16 }, (_, i) => [
    'История', 'Артём', Math.floor(i / 2) + 1, i % 2 + 1,
    i + 1, c.ladderPoints_(i + 1), 1, 0,
    i === 15 ? 'Дополнительный выход' : 'Назначен', '', ''
  ]).reverse();
  logs.getRange(4, 1, rows.length, 11).setValues(rows);
  c.refreshLogCoefficients_(central, plusFiles);
  const result = logs.getRange(4, 1, rows.length, 11).getValues();
  assert.deepEqual(result.map(row => row[4]), [15, 16, 13, 14, 11, 12, 9, 10, 7, 8, 5, 6, 3, 4, 1, 2]);
  assert.deepEqual(result.slice().sort((a, b) => a[4] - b[4]).map(row => row[5]),
    [6, 6, 6, 5, 5, 5, 4, 4, 4, 3, 3, 3, 2, 2, 2, 0]);
  assert.equal(result[0][8], 'Назначен');
  assert.equal(result[1][8], 'Дополнительный выход');
  logs.getRange(19, 1, 1, 11).clearContent();
  c.refreshLogCoefficients_(central, plusFiles);
  assert.equal(logs.getRange(5, 5).getValue(), 15);
  assert.equal(logs.getRange(5, 6).getValue(), 2);
  assert.equal(logs.getRange(5, 9).getValue(), 'Назначен');
});

test('appending a backdated series reuses existing entries and limits only new exits', () => {
  const { context: c, logs, central, plusFiles, sheet } = setup();
  c.isStudentActive_ = () => true;
  logs.getRange(4, 1, 3, 11).setValues([1, 2, 3].map((practice, i) => [
    'Студент', 'Артём', practice, 1, i + 1, 6, 1, 6, 'Назначен', '', ''
  ]));
  sheet('Артём', 2).put(4, 4, 1);
  const append = task => c.appendNormalLog_(central, plusFiles['Артём'], sheet('Артём', 2),
    1, 'Артём', 2, 'Студент', task);
  logs.put(5, 10, 0.75);
  logs.put(5, 11, new Date(2026, 10, 21));
  logs.getRange(5, 8).setFormula('=F5*G5+J5');
  const before = logs.getRange(4, 1, 3, 11).getValues();
  const formulas = Array.from(logs.formulas);
  assert.equal(append(1).ok, true);
  assert.deepEqual(logs.getRange(4, 1, 3, 11).getValues(), before);
  assert.deepEqual(Array.from(logs.formulas), formulas);
  assert.equal(c.findLastLogRow_(logs), 6);
  assert.equal(append(2).ok, true);
  assert.deepEqual(logs.getRange(7, 5, 1, 3).getValues(), [[3, 6, 1]]);
  assert.equal(append(1).ok, true);
  assert.equal(append(2).ok, true);
  assert.equal(c.findLastLogRow_(logs), 7);
  assert.match(append(3).message, /уже два выхода/);
  c.refreshLogCoefficients_(central, plusFiles);
  assert.deepEqual(logs.getRange(6, 5, 1, 2).getValues(), [[4, 5]]);
});

test('putting 1 back accepts an existing log without reverting the cell or counting a third exit', () => {
  const { context: c, dm, logs, central, plusFiles, sheet } = setup();
  dm.centralFileId = 'central';
  dm.practiceTaskCounts = {};
  c.isStudentActive_ = () => true;
  c.SpreadsheetApp.openById = () => central;
  let refreshed = 0;
  c.refreshCentral_ = () => { refreshed++; };
  const s = sheet('Артём', 2);
  s.put(4, 7, '1');
  logs.getRange(4, 1, 2, 11).setValues([
    ['Студент', 'Артём', 2, 1, 1, 6, 1, 6, 'Назначен', '', new Date(2026, 10, 20)],
    ['Студент', 'Артём', 2, 2, 2, 6, 1, 6, 'Назначен', 0.5, new Date(2026, 10, 21)]
  ]);
  const before = JSON.stringify(logs.data);
  c.handlePlusEdit_({ range: s.getRange(4, 7), oldValue: '+', source: plusFiles['Артём'] }, 'Артём');
  assert.equal(s.getRange(4, 7).getValue(), '1');
  assert.equal(refreshed, 1);
  assert.equal(JSON.stringify(logs.data), before);
  assert.equal(c.findLastLogRow_(logs), 5);
});

test('config applies shared counts, default, different Rami offset, and validates inputs', () => {
  const { context: c, dm } = setup();
  dm.practiceTaskCounts = { 1: 30, 2: 25, 3: 40 };
  c.validatePracticeTaskCounts_();
  for (const practitioner of dm.practitioners) {
    for (const [practice, count] of Object.entries(dm.practiceTaskCounts)) {
      const layout = c.plusLayout_(practitioner, Number(practice));
      assert.equal(layout.taskLastCol - layout.taskFirstCol + 1, count);
      assert.equal(layout.taskFirstCol, practitioner === 'Рами' ? 5 : 6);
    }
  }
  for (const invalid of [{ 2: 0 }, { 2: -1 }, { 2: 2.5 }, { 2: '25' }, { 2: 201 }, { 4: 25 }, { '02': 25 }, []]) {
    dm.practiceTaskCounts = invalid;
    assert.throws(() => c.validatePracticeTaskCounts_());
  }
  dm.practiceTaskCounts = {};
  assert.equal(c.practiceTaskCount_(2), 30);
});

test('shrinks and expands all practitioners, preserves marks, adjusts formulas/colors, is idempotent', () => {
  const { context: c, dm, plusFiles, central, sheet } = setup();
  dm.practiceTaskCounts = { 2: 25, 3: 40 };
  for (const name of dm.practitioners) {
    const layout = c.plusLayout_(name, 2);
    const s = sheet(name, 2);
    s.put(4, layout.taskFirstCol, '+'); s.put(5, layout.taskFirstCol + 24, 1);
    s.rules = [ruleBuilder().setRanges([s.getRange(4, 1, 2, 1)]).whenFormulaSatisfied('=$A4<>""').build()];
  }
  c.syncPracticeTaskLayouts_(central, plusFiles);
  for (const name of dm.practitioners) {
    const l = c.plusLayout_(name, 2); const s = sheet(name, 2);
    assert.equal(c.practiceTaskHeaders_(s, l).length, 25);
    assert.equal(s.getRange(4, l.taskFirstCol).getValues()[0][0], '+');
    assert.equal(s.getRange(5, l.taskLastCol).getValues()[0][0], 1);
    assert.ok(s.hidden.has(l.taskLastCol + 1));
    const formulas = s.getRange(4, l.solvedCol, 1, 2).getFormulas()[0];
    assert.ok(formulas[0].includes(`${c.columnLabel_(l.taskLastCol)}4`));
    assert.ok(formulas[1].includes('>=25,1.25'));
    assert.ok(formulas[1].includes('>=17,1'));
    assert.ok(formulas[1].includes('>=13,0.8'));
    assert.ok(s.rules.some(rule => rule.formula === '=$A4<>""'));
    assert.ok(s.rules.some(rule => rule.formula.includes('>=25')));
    const expanded = sheet(name, 3), el = c.plusLayout_(name, 3);
    assert.equal(expanded.getMaxColumns(), el.taskLastCol);
    assert.equal(expanded.getRange(3, el.taskLastCol).getDisplayValue(), '40');
    assert.equal(expanded.getRange(4, el.taskLastCol).getDisplayValue(), '');
    assert.equal(sheet(name, 1).writes, 0);
  }
  const writes = dm.practitioners.map(n => sheet(n, 2).writes + sheet(n, 3).writes);
  c.syncPracticeTaskLayouts_(central, plusFiles);
  assert.deepEqual(dm.practitioners.map(n => sheet(n, 2).writes + sheet(n, 3).writes), writes);
});

for (const marker of ['+', 1, '-', 'note']) {
  test(`refuses shrink with ${marker} in last practitioner before any writes`, () => {
    const { context: c, dm, plusFiles, central, sheet } = setup();
    dm.practiceTaskCounts = { 2: 25 };
    sheet('Немат', 2).put(4, 35, marker);
    assert.throws(() => c.syncPracticeTaskLayouts_(central, plusFiles), /есть данные/);
    for (const name of dm.practitioners) assert.equal(sheet(name, 2).writes, 0);
  });
}

test('refuses shrink with blank-result formula or historical central log', () => {
  const { context: c, dm, plusFiles, central, sheet, logs } = setup();
  dm.practiceTaskCounts = { 2: 25 };
  sheet('Рами', 2).formulas.set('4:34', '=IF(TRUE,"",1)');
  assert.throws(() => c.syncPracticeTaskLayouts_(central, plusFiles), /есть данные/);
  sheet('Рами', 2).formulas.clear();
  [ 'Студент', 'Немат', 2, 30 ].forEach((v, i) => logs.put(4, i + 1, v));
  assert.throws(() => c.syncPracticeTaskLayouts_(central, plusFiles), /Логах/);
  for (const name of dm.practitioners) assert.equal(sheet(name, 2).writes, 0);
});

test('refuses to turn unlabelled data into new task marks', () => {
  const { context: c, dm, plusFiles, central, sheet } = setup();
  dm.practiceTaskCounts = { 3: 40 };
  const s = sheet('Немат', 3);
  s.maxColumns = 45;
  s.put(4, 36, '+');
  assert.throws(() => c.syncPracticeTaskLayouts_(central, plusFiles), /без заголовков/);
  for (const name of dm.practitioners) assert.equal(sheet(name, 3).writes, 0);
});

test('force reapplies formulas with unchanged counts; shrink/grow round trip keeps marks', () => {
  const { context: c, dm, plusFiles, central, sheet } = setup();
  dm.practiceTaskCounts = { 2: 25 };
  c.syncPracticeTaskLayouts_(central, plusFiles);
  for (const name of dm.practitioners) {
    const l = c.plusLayout_(name, 2); const s = sheet(name, 2);
    s.put(4, l.taskFirstCol, '+');
    s.formulas.set(`4:${l.solvedCol}`, '=0');
  }
  c.syncPracticeTaskLayouts_(central, plusFiles, true);
  for (const name of dm.practitioners) {
    const l = c.plusLayout_(name, 2);
    assert.ok(sheet(name, 2).formulas.get(`4:${l.solvedCol}`).includes('COUNTIF'));
  }
  dm.practiceTaskCounts = { 2: 30 };
  c.syncPracticeTaskLayouts_(central, plusFiles);
  for (const name of dm.practitioners) {
    const l = c.plusLayout_(name, 2); const s = sheet(name, 2);
    assert.equal(s.getRange(4, l.taskFirstCol).getDisplayValue(), '+');
    assert.equal(s.getRange(4, l.taskLastCol).getDisplayValue(), '');
    assert.ok(!s.hidden.has(l.taskLastCol));
    assert.equal(c.practiceTaskHeaders_(s, l).length, 30);
    assert.equal(s.rules.length, 8);
  }
});

test('pending counts reject edits instead of deleting or creating log entries', () => {
  const { context: c, dm, sheet } = setup();
  dm.practiceTaskCounts = { 2: 25 };
  const s = sheet('Артём', 2);
  const event = { range: s.getRange(4, 6), source: {} };
  assert.throws(() => c.handlePlusEdit_(event, 'Артём'), /DM система → Синхронизация/);
  assert.equal(s.writes, 0);
});

test('onEdit logs task 40 after expansion for each practitioner', () => {
  const { context: c, dm, plusFiles, central, sheet } = setup();
  dm.practiceTaskCounts = { 3: 40 };
  c.syncPracticeTaskLayouts_(central, plusFiles);
  dm.centralFileId = 'central';
  c.SpreadsheetApp.openById = () => central;
  c.removeLogRecord_ = () => {}; c.refreshCentral_ = () => {};
  const appended = [];
  c.appendNormalLog_ = (...args) => { appended.push([args[4], args[5], args[7]]); return { ok: true }; };
  for (const name of dm.practitioners) {
    const s = sheet(name, 3), layout = c.plusLayout_(name, 3);
    s.put(4, layout.taskLastCol, '1');
    c.handlePlusEdit_({ range: s.getRange(4, layout.taskLastCol), source: plusFiles[name], oldValue: '+' }, name);
  }
  assert.deepEqual(appended, [['Артём', 3, '40'], ['Рами', 3, '40'], ['Немат', 3, '40']]);
});

test('group synchronization uses per-practice widths and preserves existing marks', () => {
  const { context: c, dm, plusFiles, sheet, logs } = setup();
  dm.practiceTaskCounts = { 2: 25, 3: 40 };
  const common = new Sheet('Общий', 14);
  dm.practitioners.forEach((name, i) => {
    [name + ' студент', name, '', 'Да'].forEach((v, j) => common.put(4 + i, 1 + j, v));
    for (let practice = 1; practice <= 3; practice++) {
      const s = sheet(name, practice), l = c.plusLayout_(name, practice);
      s.put(4, 1, name + ' студент'); s.put(5, 1, '');
      s.put(4, l.taskFirstCol, '+');
    }
  });
  let cwCalled = false, refreshed = false, reconciled = false;
  c.syncCwRoster_ = () => { cwCalled = true; };
  c.refreshCentral_ = () => { refreshed = true; };
  c.reconcilePlusResults_ = (_central, _files, states) => {
    reconciled = true;
    for (const name of dm.practitioners) {
      assert.equal(states[name][2].tasks[0].length, 25);
      assert.equal(states[name][3].tasks[0].length, 40);
      assert.equal(states[name][2].tasks[0][0], '+');
      assert.equal(states[name][3].tasks[0][39], '');
    }
  };
  c.syncGroups_({ getSheetByName: name => name === 'Общий' ? common : logs }, plusFiles);
  assert.ok(cwCalled && reconciled && refreshed);
  dm.practiceTaskCounts[3] = 35;
  sheet('Немат', 3).put(4, 45, '+');
  cwCalled = false; reconciled = false; refreshed = false;
  assert.throws(() => c.syncGroups_({ getSheetByName: name => name === 'Общий' ? common : logs }, plusFiles), /есть данные/);
  assert.ok(!cwCalled && !reconciled && !refreshed);
});

test('snapshot, reconciliation and notes include tasks beyond 30 and exclude removed columns', () => {
  const { context: c, dm, plusFiles, central, sheet } = setup();
  dm.practiceTaskCounts = { 2: 25, 3: 40 };
  c.syncPracticeTaskLayouts_(central, plusFiles);
  sheet('Артём', 3).put(4, 45, 1);
  sheet('Рами', 3).put(5, 43, '-');
  const snapshots = c.collectSnapshots_(plusFiles);
  assert.equal(snapshots.sheets['Рами'][2].tasks[0].length, 25);
  assert.equal(snapshots.sheets['Артём'][3].tasks[0].length, 40);
  const appended = [];
  c.appendNormalLog_ = (...args) => { appended.push(['normal', args[5], args[6], args[7]]); return { ok: true }; };
  c.appendPenaltyLog_ = (...args) => { appended.push(['penalty', args[2], args[3], args[4]]); };
  c.reconcilePlusResults_(central, plusFiles, snapshots.sheets);
  assert.deepEqual(appended, [['normal', 3, 'Студент', '40'], ['penalty', 3, 'Второй', '39']]);
  c.clearPlusNotes_(plusFiles);
});

test('default coefficient boundaries use the configured count and include 1.25', () => {
  const { context: c, dm } = setup();
  for (const count of [1, 25, 30, 40, 200]) {
    dm.practiceTaskCounts = { 2: count };
    const layout = c.plusLayout_('Рами', 2);
    const formula = c.plusCountFormulas_(layout, count, 2)[0][1];
    const match = formula.match(/IF\(B4>=(\d+),1\.25,IF\(B4>=(\d+),1,IF\(B4>=(\d+),0\.8,0\.5\)\)\)/);
    assert.ok(match);
    assert.equal(Number(match[1]), count);
    assert.equal(Number(match[2]), Math.floor(2 * count / 3) + 1);
    assert.equal(Number(match[3]), Math.ceil(count / 2));
    for (let solved = 0; solved <= count; solved++) {
      const coefficient = solved >= Number(match[1]) ? 1.25 : solved >= Number(match[2]) ? 1 : solved >= Number(match[3]) ? .8 : .5;
      const expected = solved === count ? 1.25 : solved * 3 > count * 2 ? 1 : solved * 2 >= count ? .8 : .5;
      assert.equal(coefficient, expected);
    }
  }
});

test('custom coefficient boundaries are validated and used per practice', () => {
  const { context: c, dm } = setup();
  dm.practiceTaskCounts = { 1: 30, 2: 25 };
  dm.practiceCoefficientThresholds = {
    1: { '0.5': 0, '0.8': 5, '1': 8, '1.25': 10 },
    2: { '0.5': 0, '0.8': 7, '1': 12, '1.25': 20 }
  };
  c.validatePracticeTaskCounts_();
  const layout = c.plusLayout_('Рами', 2);
  const formula = c.plusCountFormulas_(layout, 25, 2)[0][1];
  assert.ok(formula.includes('B4>=20,1.25'));
  assert.ok(formula.includes('B4>=12,1'));
  assert.ok(formula.includes('B4>=7,0.8'));

  for (const invalid of [
    { 2: { '0.5': 1, '0.8': 7, '1': 12, '1.25': 20 } },
    { 2: { '0.5': 0, '0.8': 12, '1': 7, '1.25': 20 } },
    ...[-1, 20.5, '26', Infinity, NaN, Number.MAX_SAFE_INTEGER + 1].map(value =>
      ({ 2: { '0.5': 0, '0.8': 7, '1': 12, '1.25': value } })),
    { 2: { '0.5': 0, '0.8': 7, '1': 12 } },
    { 4: { '0.5': 0, '0.8': 7, '1': 12, '1.25': 20 } }
  ]) {
    dm.practiceCoefficientThresholds = invalid;
    assert.throws(() => c.validatePracticeTaskCounts_());
  }
});

test('unreachable coefficient threshold applies to all practitioners without adding tasks or losing marks', () => {
  const { context: c, dm, central, plusFiles, sheet } = setup();
  dm.practiceTaskCounts = { 2: 20 };
  dm.practiceCoefficientThresholds = { 2: { '0.5': 0, '0.8': 10, '1': 15, '1.25': 21 } };
  const marks = Array.from({ length: 20 }, (_, index) => index % 2 ? '1' : '+');
  for (const name of dm.practitioners) {
    const layout = c.plusLayout_(name, 2);
    sheet(name, 2).getRange(4, layout.taskFirstCol, 1, 20).setValues([marks]);
  }
  c.syncPracticeTaskLayouts_(central, plusFiles);
  for (const name of dm.practitioners) {
    const layout = c.plusLayout_(name, 2);
    const s = sheet(name, 2);
    const solved = c.columnLabel_(layout.solvedCol);
    const first = c.columnLabel_(layout.taskFirstCol);
    const last = c.columnLabel_(layout.taskLastCol);
    assert.equal(c.practiceTaskHeaders_(s, layout).length, 20);
    assert.deepEqual(s.getRange(4, layout.taskFirstCol, 1, 20).getValues(), [marks]);
    assert.equal(s.getRange(4, layout.coefficientCol).getFormulas()[0][0],
      `=IF(A4="","",IF(${solved}4>=21,1.25,IF(${solved}4>=15,1,IF(${solved}4>=10,0.8,0.5))))`);
    assert.equal(s.getRange(4, layout.solvedCol).getFormulas()[0][0],
      `=IF(A4="","",COUNTIF(${first}4:${last}4,"+")+COUNTIF(${first}4:${last}4,"1"))`);
    assert.ok(s.rules.some(rule => rule.formula === `=AND($A4<>"",${solved}4>=15,${solved}4<21)`));
  }
  dm.practiceCoefficientThresholds[2] = { '0.5': 0, '0.8': 21, '1': 22, '1.25': 777 };
  c.validatePracticeTaskCounts_();
});

test('expanded roster repairs row 34 and grows the grid without changing marks', () => {
  const { context: c, dm, plusFiles, central, sheet } = setup();
  dm.studentsPerGroup = 40;
  dm.practiceTaskCounts = {};
  for (const name of dm.practitioners) {
    const s = sheet(name, 1), layout = c.plusLayout_(name, 1);
    s.put(34, 1, 'Лазаренко Владислав Андреевич');
    s.put(34, layout.taskFirstCol, '+');
    s.put(4, layout.taskFirstCol, 1);
    if (layout.presenceCol) s.put(34, layout.presenceCol, 'Да');
  }
  c.syncPracticeTaskLayouts_(central, plusFiles);
  for (const name of dm.practitioners) {
    const s = sheet(name, 1), layout = c.plusLayout_(name, 1);
    assert.equal(s.getMaxRows(), 43);
    assert.ok(s.formattedRows.has(34));
    assert.equal(s.validations.get(34), 'Да,Нет');
    assert.ok(s.getRange(34, layout.solvedCol).getFormulas()[0][0].includes('COUNTIF'));
    assert.ok(s.getRange(43, layout.coefficientCol).getFormulas()[0][0].includes('1.25'));
    assert.equal(s.getRange(34, 1).getDisplayValue(), 'Лазаренко Владислав Андреевич');
    assert.equal(s.getRange(34, layout.taskFirstCol).getDisplayValue(), '+');
    assert.equal(s.getRange(4, layout.taskFirstCol).getValues()[0][0], 1);
    if (layout.presenceCol) assert.equal(s.getRange(34, layout.presenceCol).getDisplayValue(), 'Да');
    assert.ok(s.rules.some(rule => rule.getRanges().some(range => range.height === 40)));
  }
  const writes = sheet('Немат', 1).writes;
  c.syncPracticeTaskLayouts_(central, plusFiles);
  assert.equal(sheet('Немат', 1).writes, writes);
  c.syncPracticeTaskLayouts_(central, plusFiles, true);
  assert.equal(sheet('Немат', 1).getRange(34, 6).getDisplayValue(), '+');
});

test('roster overflow stops synchronization before changing worksheets', () => {
  const { context: c, plusFiles, logs, sheet } = setup();
  const common = new Sheet('Общий', 14);
  for (let i = 0; i < 3; i++) {
    common.put(4 + i, 1, `Студент ${i}`);
    common.put(4 + i, 2, 'Немат');
  }
  assert.throws(() => c.syncGroups_({ getSheetByName: name => name === 'Общий' ? common : logs }, plusFiles), /Немат: 3 студентов при лимите 2/);
  assert.equal(sheet('Немат', 1).writes, 0);
});

test('presence dropdown follows roster, restores on new student, and preserves values', () => {
  const { context: c, dm, sheet } = setup();
  for (const name of ['Артём', 'Немат']) {
    const s = sheet(name, 1), layout = c.plusLayout_(name, 1);
    s.put(4, 2, 'Да'); s.put(5, 2, 'Нет');
    const before = JSON.stringify(s.data);
    c.syncPresenceValidation_(s, layout, [['Студент'], [' ']]);
    assert.equal(s.validations.get(4), 'Да,Нет');
    assert.equal(s.validations.get(5), null);
    assert.equal(JSON.stringify(s.data), before);
    c.syncPresenceValidation_(s, layout, [[''], ['']]);
    assert.equal(s.validations.get(4), null);
    c.syncPresenceValidation_(s, layout, [[''], ['Новый студент']]);
    assert.equal(s.validations.get(4), null);
    assert.deepEqual(Array.from(s.validations.get(5).values), ['Да', 'Нет']);
    assert.equal(JSON.stringify(s.data), before);
  }
  const rami = sheet('Рами', 1);
  c.syncPresenceValidation_(rami, c.plusLayout_('Рами', 1), [[''], ['']]);
  assert.equal(rami.validations.get(4), 'Да,Нет');
});

test('ordinary synchronization replaces old coefficient thresholds without changing marks', () => {
  const { context: c, dm, plusFiles, central, sheet } = setup();
  dm.practiceCoefficientThresholds = { 2: { '0.5': 0, '0.8': 25, '1': 25, '1.25': 25 } };
  c.syncPracticeTaskLayouts_(central, plusFiles);
  const s = sheet('Немат', 2);
  s.put(4, 6, '+'); s.put(4, 7, 1);
  const before = JSON.stringify(s.data);
  dm.practiceCoefficientThresholds[2] = { '0.5': 0, '0.8': 9, '1': 15, '1.25': 24 };
  c.syncPracticeTaskLayouts_(central, plusFiles);
  assert.equal(s.getRange(4, 4).getFormulas()[0][0], '=IF(A4="","",IF(C4>=24,1.25,IF(C4>=15,1,IF(C4>=9,0.8,0.5))))');
  assert.equal(JSON.stringify(s.data), before);
});

test('control works have independent solved-task thresholds and count all six task columns', () => {
  const { context: c, dm } = setup();
  dm.cwRequiredSolvedTasks = { 1: 3, 2: 5 };
  const first = c.krStatusFormula_(4, 1);
  const second = c.krStatusFormula_(4, 2);
  for (const col of ['E', 'F', 'G', 'H', 'I', 'J']) {
    assert.ok(first.includes(`'CW'!$${col}$3:$${col}$92,">=3"`));
    assert.ok(second.includes(`'CW'!$${col}$96:$${col}$185,">=3"`));
  }
  assert.equal((first.match(/COUNTIFS/g) || []).length, 6);
  assert.ok(first.endsWith('>=3,"зачет","незачет"))'));
  assert.ok(second.endsWith('>=5,"зачет","незачет"))'));
  for (const invalid of [null, [], {}, { 1: 4 }, { 1: 0, 2: 4 }, { 1: 4, 2: 7 },
    { 1: '4', 2: 4 }, { 1: 3.5, 2: 4 }, { 1: 4, 2: 4, 3: 4 }]) {
    dm.cwRequiredSolvedTasks = invalid;
    assert.throws(() => c.validateControlWorkSettings_(), /cwRequiredSolvedTasks/);
  }
  dm.cwRequiredSolvedTasks = { 1: 1, 2: 6 };
  c.validateControlWorkSettings_();
});

test('five-task CW upgrade preserves scores and attempts and applies sixth-task formulas and coloring', () => {
  const { context: c, dm } = setup();
  dm.cwRequiredSolvedTasks = { 1: 3, 2: 5 };
  const cw = new Sheet('CW', 9);
  cw.getRange(3, 1, 1, 9).setValues([['Студент', 'Рами', 2, 4.5, 4, 3.5, 1.5, 0, '']]);
  cw.getRange(96, 1, 1, 9).setValues([['Студент', 'Артём', 3, 2, 0, 1, 4, 3, 0]]);
  const oldFirst = cw.getRange(3, 1, 1, 9).getValues()[0];
  const oldSecond = cw.getRange(96, 1, 1, 9).getValues()[0];
  cw.rules = [ruleBuilder().whenFormulaSatisfied('=COUNTIF(E3:I3,">=3")>=4')
    .setRanges([cw.getRange(3, 1, 90, 1)]).build(),
    ruleBuilder().whenFormulaSatisfied('=C3>1').setRanges([cw.getRange(3, 3, 90, 1)]).build()];
  const central = { getSheetByName: () => cw };
  c.syncControlWorkLayout_(central);
  assert.equal(cw.getMaxColumns(), 10);
  for (const [header, first, before] of [[1, 3, oldFirst], [95, 96, oldSecond]]) {
    assert.equal(cw.getRange(header, 10).getValue(), '6');
    assert.deepEqual(cw.getRange(first, 1, 1, 9).getValues()[0], before);
    assert.equal(cw.getRange(first, 4).getFormulas()[0][0],
      `=IF(A${first}="","",SUM(E${first}:J${first})*IF(C${first}="",1,1/2^(C${first}-1)))`);
    assert.deepEqual(cw.validations.get(first), { values: undefined, show: undefined, min: 0, max: 4, allowInvalid: false });
  }
  assert.ok(cw.rules.some(rule => rule.formula === '=AND($A3<>"",COUNTIF(E3:J3,">=3")>=3)'));
  assert.ok(cw.rules.some(rule => rule.formula === '=AND($A96<>"",COUNTIF(E96:J96,">=3")>=5)'));
  assert.ok(cw.rules.some(rule => rule.formula === '=C3>1'));
  cw.put(3, 10, 3.5); cw.put(96, 10, 4);
  c.syncControlWorkLayout_(central);
  assert.equal(cw.getRange(3, 10).getValue(), 3.5);
  assert.equal(cw.getRange(96, 10).getValue(), 4);
  assert.equal(cw.rules.length, 3);
  assert.equal(cw.getRange(92, 4).getFormulas()[0][0], '=IF(A92="","",SUM(E92:J92)*IF(C92="",1,1/2^(C92-1)))');
  assert.equal(cw.getRange(185, 4).getFormulas()[0][0], '=IF(A185="","",SUM(E185:J185)*IF(C185="",1,1/2^(C185-1)))');
});

test('CW removes stale green row fills without changing results, unrelated colors or pass thresholds', () => {
  const { context: c, dm } = setup();
  dm.cwRequiredSolvedTasks = { 1: 3, 2: 3 };
  const cw = new Sheet('CW', 10);
  const central = { getSheetByName: () => cw, toast() {} };
  c.SpreadsheetApp.openById = () => central;
  dm.centralFileId = 'central';
  const rows = [3, 92, 96, 97, 104, 106, 115, 185];
  rows.forEach((row, i) => {
    cw.getRange(row, 1, 1, 10).setValues([['Имя', 'Немат', 1, 12, 4, 4, 4, '', '', '']]);
    cw.getRange(row, 4).setFormula(`=SUM(E${row}:J${row})`);
    for (let col = 1; col <= 10; col++) cw.fills.set(`${row}:${col}`, i % 2 ? '#c6e0b4' : '#D8EDD3');
  });
  cw.fills.set('100:1', '#c6e0b4');
  cw.fills.set('100:6', '#d8edd3');
  for (let col = 1; col <= 10; col++) cw.fills.set(`95:${col}`, '#c6e0b4');
  const before = JSON.stringify([cw.data, Array.from(cw.formulas), cw.writes]);
  assert.equal(c.repairCwHighlights(), rows.length);
  assert.equal(c.repairCwHighlights(), 0);
  assert.equal(JSON.stringify([cw.data, Array.from(cw.formulas), cw.writes]), before);
  for (const row of rows) {
    const expected = Array(10).fill('#ffffff');
    expected[2] = '#FFF2CC';
    assert.deepEqual(cw.getRange(row, 1, 1, 10).getBackgrounds()[0], expected);
  }
  assert.equal(cw.fills.get('100:6'), '#d8edd3');
  assert.equal(cw.fills.get('100:1'), '#c6e0b4');
  assert.equal(cw.fills.get('95:3'), '#c6e0b4');
  for (let col = 1; col <= 10; col++) cw.fills.set(`97:${col}`, '#c6e0b4');
  c.syncControlWorkLayout_(central);
  assert.equal(cw.fills.get('97:3'), '#FFF2CC');
  assert.equal(cw.rules.length, 2);
  cw.rules.forEach((rule, i) => {
    const [range] = rule.getRanges();
    assert.deepEqual([range.getRow(), range.getColumn(), range.getNumRows(), range.getNumColumns()],
      [i ? 96 : 3, 1, 90, 1]);
    assert.match(rule.formula, />=3\)$/);
  });
});

test('CW roster synchronization keeps six scores and attempts separately for each KR when students move', () => {
  const { context: c } = setup();
  const cw = new Sheet('CW', 10);
  const common = new Sheet('Общий', 14);
  common.getRange(4, 1, 3, 2).setValues([['Второй', 'Немат'], ['Студент', 'Рами'], ['Новый', 'Артём']]);
  cw.getRange(3, 1, 2, 10).setValues([
    ['Студент', 'Артём', 1, 0, 4, 3.5, 2, 1, 0, 3],
    ['Второй', 'Рами', 2, 0, 1, 0, 4, 3, 2, 4]
  ]);
  cw.getRange(96, 1, 2, 10).setValues([
    ['Студент', 'Артём', 3, 0, 0, 1, 2, 3, 4, 0.5],
    ['Второй', 'Рами', 4, 0, 4, 4, 3, 2, 1, 3.5]
  ]);
  const central = { getSheetByName: name => name === 'CW' ? cw : common };
  const first = cw.getRange(3, 1, 2, 10).getValues();
  const second = cw.getRange(96, 1, 2, 10).getValues();
  c.syncCwRoster_(central);
  for (const [start, saved] of [[3, first], [96, second]]) {
    const result = cw.getRange(start, 1, 3, 10).getValues();
    assert.deepEqual(result.map(row => row.slice(0, 2)), [['Второй', 'Немат'], ['Студент', 'Рами'], ['Новый', 'Артём']]);
    assert.equal(result[0][2], saved[1][2]); assert.equal(result[1][2], saved[0][2]);
    assert.deepEqual(result[0].slice(4), saved[1].slice(4));
    assert.deepEqual(result[1].slice(4), saved[0].slice(4));
    assert.deepEqual(result[2].slice(4), Array(6).fill(''));
  }
  const before = JSON.stringify(cw.data);
  c.syncCwRoster_(central);
  assert.equal(JSON.stringify(cw.data), before);
});

test('tier update changes only the two tier columns and matches students in ranking order', () => {
  const { context: c, dm } = setup();
  dm.centralFileId = 'central';
  const common = new Sheet('Общий', 14);
  const ranking = new Sheet('Рейтинг', 8);
  common.getRange(4, 1, 2, 11).setValues([
    ['Первый', 'Артём', '', 'Да', 7, 0, '', '', 'F', '', 0.5],
    ['Второй', 'Рами', '', 'Да', 45, 21, '', '', 'A', 1, '']
  ]);
  ranking.getRange(4, 1, 2, 6).setValues([
    ['Второй', 'Рами', 45, 21, 'A', 'Заметка'],
    ['Первый', 'Артём', 7, 0, 'F', '']
  ]);
  c.SpreadsheetApp.openById = () => ({
    getSheetByName: name => ({ 'Общий': common, 'Рейтинг': ranking })[name],
    toast() {}
  });
  c.SpreadsheetApp.flush = () => {
    assert.equal(common.getRange(4, 9).getFormulas()[0][0],
      '=IF(A4="","",IF(AND(E4+IF(K4="",0,K4)>=45,F4+IF(J4="",0,J4)>=22),"S",IF(AND(E4+IF(K4="",0,K4)>=30,F4+IF(J4="",0,J4)>=14),"A",IF(E4+IF(K4="",0,K4)>=7.5,"B","F"))))');
    common.put(4, 9, 'B');
    common.put(5, 9, 'S');
  };
  c.applyTierThresholds();
  assert.equal(common.getRange(5, 9).getFormulas()[0][0], c.tierFormula_(5));
  assert.deepEqual(common.getRange(4, 10, 2, 2).getValues(), [['', 0.5], [1, '']]);
  assert.deepEqual(ranking.getRange(4, 1, 2, 6).getValues(), [
    ['Второй', 'Рами', 45, 21, 'S', 'Заметка'],
    ['Первый', 'Артём', 7, 0, 'B', '']
  ]);
});

test('ranking sorts by D plus CW across tiers, breaks ties by name, and excludes inactive students', () => {
  const { context: c } = setup();
  const common = new Sheet('Общий', 14);
  const ranking = new Sheet('Рейтинг', 8);
  common.getRange(4, 1, 7, 9).setValues([
    ['Много D', 'Артём', '', 'Да', 20, 0, '', '', 'S'],
    ['Много CW', 'Рами', '', 'Да', 5, 30, '', '', 'F'],
    ['Высокий тир', 'Немат', '', 'Да', 1, 0, '', '', 'S'],
    ['Дробные', 'Рами', '', 'Да', 10.25, '12,5', '', '', 'B'],
    ['Анна', 'Артём', '', 'Да', 10, 10, '', '', 'F'],
    ['Ушёл', 'Немат', '', 'Нет', 100, 100, '', '', 'S'],
    ['Нет баллов', 'Рами', '', 'Да', '', '', '', '', 'F']
  ]);
  const original = JSON.stringify(common.data);
  ranking.put(12, 1, 'Старая запись');
  c.refreshRanking_({ getSheetByName: name => name === 'Общий' ? common : ranking });
  assert.deepEqual(ranking.getRange(4, 1, 6, 1).getValues(), [
    ['Много CW'], ['Дробные'], ['Анна'], ['Много D'], ['Высокий тир'], ['Нет баллов']
  ]);
  assert.deepEqual(ranking.getRange(4, 3, 1, 3).getValues(), [[5, 30, 'F']]);
  assert.equal(ranking.getRange(12, 1).getValue(), '');
  assert.equal(JSON.stringify(common.data), original);
});

test('CW hides inactive students in both KR blocks and restores them without changing scores or formulas', () => {
  const { context: c, dm } = setup();
  dm.commonLastRow = 7;
  const cw = new Sheet('CW', 10);
  const common = new Sheet('Общий', 14);
  const ranking = new Sheet('Рейтинг', 8);
  common.getRange(4, 1, 4, 9).setValues([
    ['Остаётся', 'Артём', '', 'Да', 0, 13, '', '', 'F'],
    ['Ушёл', 'Рами', '', 'Нет', 0, 15, '', '', 'F'],
    ['Тоже ушёл', 'Немат', '', ' no ', 0, 10, '', '', 'F'],
    ['Без отметки', 'Артём', '', '', 0, 0, '', '', 'F']
  ]);
  for (const first of [3, 96]) {
    cw.getRange(first, 1, 4, 10).setValues([
      ['Ушёл', 'Рами', first === 3 ? 2 : 3, 0, 4, 3.5, 2, 1, 0, 3],
      ['Тоже ушёл', 'Немат', 1, 0, 0, 1, 2, 3, 4, 0.5],
      ['Остаётся', 'Артём', 1, 0, 3, 4, 4, 2, '', ''],
      ['Без отметки', 'Артём', '', 0, '', '', '', '', '', '']
    ]);
    cw.getRange(first, 4).setFormula(`=SUM(E${first}:J${first})`);
  }
  const central = { getSheetByName: name => ({ CW: cw, 'Общий': common, 'Рейтинг': ranking })[name] };
  const original = JSON.stringify(cw.data);
  const originalFormulas = Array.from(cw.formulas);
  const writes = cw.writes;
  c.syncCwVisibility_(central);
  assert.deepEqual(Array.from(cw.hiddenRows), [3, 4, 96, 97]);
  assert.equal(cw.writes, writes, 'visibility must not write results');
  assert.equal(JSON.stringify(cw.data), original);
  assert.deepEqual(Array.from(cw.formulas), originalFormulas);
  c.refreshRanking_(central);
  assert.deepEqual(ranking.getRange(4, 1, 2, 1).getValues(), [['Остаётся'], ['Без отметки']]);
  assert.equal(ranking.getRange(6, 1).getValue(), '');
  common.put(5, 4, 'Да');
  c.openPlusFiles_ = () => ({}); c.refreshLogCoefficients_ = () => {};
  c.refreshPlusTotals_ = () => {};
  c.refreshCentral_(central);
  assert.deepEqual(Array.from(cw.hiddenRows), [4, 97]);
  assert.equal(cw.writes, writes);
  assert.equal(JSON.stringify(cw.data), original);
  assert.deepEqual(Array.from(cw.formulas), originalFormulas);
  assert.ok(ranking.getRange(4, 1, 3, 1).getValues().some(row => row[0] === 'Ушёл'));
  common.put(6, 4, 'Да');
  c.syncCwVisibility_(central);
  assert.equal(cw.hiddenRows.size, 0);
  assert.equal(JSON.stringify(cw.data), original);
});

test('CW roster sync preserves both KR results for inactive students before hiding and returning them', () => {
  const { context: c, dm } = setup();
  dm.commonLastRow = 5;
  const cw = new Sheet('CW', 10);
  const common = new Sheet('Общий', 14);
  common.getRange(4, 1, 2, 4).setValues([['Активный', 'Артём', '', 'Да'], ['Ушёл', 'Рами', '', 'Нет']]);
  cw.getRange(3, 1, 2, 10).setValues([
    ['Ушёл', 'Рами', 2, 0, 4, 3, 2, 1, 0, 3.5],
    ['Активный', 'Артём', 1, 0, 3, 3, 4, 0, 1, 2]
  ]);
  cw.getRange(96, 1, 2, 10).setValues([
    ['Активный', 'Артём', 1, 0, 4, 2, 3, 1, 0, 4],
    ['Ушёл', 'Рами', 4, 0, 1, 2, 3, 4, 0.5, 0]
  ]);
  const central = { getSheetByName: name => name === 'CW' ? cw : common };
  c.syncCwRoster_(central);
  c.syncCwVisibility_(central);
  assert.deepEqual(Array.from(cw.hiddenRows), [4, 97]);
  assert.deepEqual(cw.getRange(4, 5, 1, 6).getValues(), [[4, 3, 2, 1, 0, 3.5]]);
  assert.deepEqual(cw.getRange(97, 5, 1, 6).getValues(), [[1, 2, 3, 4, 0.5, 0]]);
  assert.equal(cw.getRange(4, 3).getValue(), 2);
  assert.equal(cw.getRange(97, 3).getValue(), 4);
  const scores = JSON.stringify(cw.data);
  common.put(5, 4, 'Да');
  c.syncCwRoster_(central);
  c.syncCwVisibility_(central);
  assert.equal(cw.hiddenRows.size, 0);
  assert.equal(JSON.stringify(cw.data), scores);
});

test('occupied CW sixth-task column stops upgrade before any writes', () => {
  const { context: c } = setup();
  const cw = new Sheet('CW', 10);
  cw.put(95, 10, 'Примечания');
  assert.throws(() => c.syncControlWorkLayout_({ getSheetByName: () => cw }), /столбец J занят/);
  assert.equal(cw.writes, 0);
});

test('D formulas still trim names after synchronization', () => {
  const { context: c, dm } = setup();
  const common = new Sheet('Общий', 14);
  c.openPlusFiles_ = () => ({}); c.refreshLogCoefficients_ = () => {};
  c.refreshRanking_ = () => {}; c.refreshPlusTotals_ = () => {};
  c.syncCwVisibility_ = () => {};
  c.refreshCentral_({ getSheetByName: () => common });
  assert.equal(common.getRange(4, 5).getFormulas()[0][0], '=IF(A4="","",SUMIF(\'Логи\'!$A$4:$A$20,TRIM(A4),\'Логи\'!$H$4:$H$20))');
  assert.equal(common.getRange(4, 7).getFormulas()[0][0], c.krStatusFormula_(4, 1));
  assert.equal(common.getRange(4, 8).getFormulas()[0][0], c.krStatusFormula_(4, 2));
  assert.equal(common.getRange(4, 9).getFormulas()[0][0], c.tierFormula_(4));
});

// Optional real bridge integration: pass the path of the separate private repository.
if (process.env.DM_BOT_BRIDGE_PATH) {
  for (const name of ['Артём', 'Рами', 'Немат']) {
    test(`real Apps Script bridge reads mixed lengths for ${name}`, () => {
      const { context: c, dm, plusFiles, central, sheet } = setup();
      dm.practiceTaskCounts = { 2: 25, 3: 40 };
      c.syncPracticeTaskLayouts_(central, plusFiles);
      const common = new Sheet('Общий', 14);
      ['ФИО', 'Практик', 'TG', 'Прод'].forEach((v, i) => common.put(3, i + 1, v));
      ['Студент', name, '@student', 'Да'].forEach((v, i) => common.put(4, i + 1, v));
      for (let practice = 1; practice <= 3; practice++) {
        const layout = c.plusLayout_(name, practice); const s = sheet(name, practice);
        if (layout.presenceCol) s.put(4, layout.presenceCol, 'Да');
        for (let col = layout.taskFirstCol; col <= layout.taskLastCol; col++) s.put(4, col, '+');
      }
      dm.centralFileId = 'central'; dm.practitioners.forEach(n => dm.plusFileIds[n] = n);
      c.SpreadsheetApp.openById = id => id === 'central' ? { getSheetByName: () => common } : plusFiles[id];
      vm.runInContext(fs.readFileSync(process.env.DM_BOT_BRIDGE_PATH, 'utf8'), c);
      for (const practice of [1, 2, 3]) {
        const result = c.bridge_readDistributionProblem_(dm.practitioners.indexOf(name) + 1, practice);
        assert.equal(result.tasks.length, practice === 1 ? 30 : practice === 2 ? 25 : 40);
        assert.equal(result.students[0].semesterSolved, 95);
        assert.equal(result.students[0].candidateTaskKeys.length, result.tasks.length);
        assert.equal(result.students[0].slots, 2);
      }
      dm.practiceTaskCounts[2] = 24;
      assert.throws(() => c.bridge_readDistributionProblem_(dm.practitioners.indexOf(name) + 1, 2), /Синхронизация|Применить задачи и коэффициенты/);
    });
  }
}
