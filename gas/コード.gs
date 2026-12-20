/**
 * スプレッドシートの読み書きと、入力の確認だけをする。シフトの計算と画面は index.html にある。
 * 名前の最後が _ の関数は、画面から呼べない（GAS の決まり）。
 *
 * 次の行は、このスクリプトが触れるファイルを、このスプレッドシートだけに限る設定。
 * @OnlyCurrentDoc
 */

const SETTING_SHEET = '設定';
const WEEKDAYS = ['日', '月', '火', '水', '木', '金', '土'];

// 「設定」シートを初めて作るときに入れる仮の中身。FIRST_REQUIRED は日曜から土曜の順
const FIRST_STAFF = ['Aさん', 'Bさん', 'Cさん', 'Dさん', 'Eさん', 'Fさん', 'Gさん'];
const FIRST_REQUIRED = [0, 3, 3, 4, 3, 3, 3];

// 「設定」シートの F 列の見出し。日曜と祝日のほかに全員休みにする日を、「2027/1/4」の形で下に並べる
const CLOSED_HEADER = '全員休みの日';
const CLOSED_COLUMN = 6;

// 月のシートで、全員休みの日の列に付ける色
const CLOSED_COLOR = '#e2e6ec';

// 休みの希望を、マスに書くときの文字
const REQUEST_MARKS = { off: '希', paid: '有' };

// 希望を提出したかどうかを書く列の見出しと、提出した人のマスに書く文字。列は、最後の日付の右に置く
const SUBMIT_HEADER = '提出';
const SUBMIT_MARK = '済';

const RELOAD_MESSAGE = 'ページを開き直して、もう一度やってください。';

// アプリの URL を開いたときに画面を返す。viewport は index.html に書いても効かないので、ここで付ける
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('シフト管理')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// 設定と、その月と前の月の表を返す。前の月は、月をまたぐ連勤を数えるために使う
function loadMonth(monthKey) {
  checkMonthKey_(monthKey);
  return {
    staff: readStaff_(),
    required: readRequired_(),
    closedDays: readClosedTexts_().map(toDateKey_).filter(Boolean),
    months: [getPreviousMonthKey_(monthKey), monthKey].map((key) => ({ monthKey: key, people: readPeople_(key) })),
  };
}

// 1人分の、その月の休みの希望だけを書きかえて、提出済みにする。closedDays は、その月の全員休みの日（日曜と祝日も入る）
function saveRequests({ monthKey, name, requests, closedDays }) {
  checkMonthKey_(monthKey);
  withLock_(() => {
    if (!readStaff_().includes(name)) throw new Error(`「${name}」が見つかりません。${RELOAD_MESSAGE}`);
    const sheet = getMonthSheet_(monthKey) ?? createMonthSheet_(monthKey);
    addMissingRows_(sheet, [name]);
    updateMarks_(sheet, monthKey, (rowName, dateKey, mark) =>
      rowName === name ? { ...mark, request: requests[dateKey] in REQUEST_MARKS ? requests[dateKey] : null } : mark);
    markSubmitted_(sheet, monthKey, name);
    updateClosedColumns_(sheet, monthKey, closedDays);
  });
}

// その月の出勤（○）だけを書きかえる。休みの希望は、書く直前のシートの中身をそのまま残す
function saveShifts({ monthKey, shifts, closedDays }) {
  checkMonthKey_(monthKey);
  withLock_(() => {
    const names = Object.keys(shifts);
    const knownNames = [...readStaff_(), ...readPeople_(monthKey).map((person) => person.name)];
    const unknownName = names.find((name) => !knownNames.includes(name));
    if (unknownName) throw new Error(`「${unknownName}」が見つかりません。${RELOAD_MESSAGE}`);

    const sheet = getMonthSheet_(monthKey) ?? createMonthSheet_(monthKey);
    addMissingRows_(sheet, names);
    updateMarks_(sheet, monthKey, (rowName, dateKey, mark) =>
      ({ ...mark, isWorking: Boolean(shifts[rowName]?.includes(dateKey)) }));
    updateClosedColumns_(sheet, monthKey, closedDays);
  });
}

// 曜日ごとに必要な人数と、全員休みの日を書きかえる。全員休みの日は、足した日と消した日だけを受け取る
function saveRules({ required, addedClosedDays, removedClosedDays }) {
  const isValid = required.length === 7 && required.every((count) => Number.isInteger(count) && count >= 0);
  if (!isValid) throw new Error('必要な人数は、0以上の数字で入れてください。');
  if (![...addedClosedDays, ...removedClosedDays].every((dateKey) => toDateKey_(dateKey) === dateKey)) throw new Error('日付の形が正しくありません。');
  withLock_(() => {
    getSettingSheet_().getRange(2, 4, 7, 1).setValues(required.map((count) => [count]));
    if (addedClosedDays.length + removedClosedDays.length === 0) return;

    writeClosedDays_(addedClosedDays, removedClosedDays);
    for (const dateKey of addedClosedDays) paintDay_(getMonthSheet_(dateKey.slice(0, 7)), dateKey, CLOSED_COLOR);
    for (const dateKey of removedClosedDays) paintDay_(getMonthSheet_(dateKey.slice(0, 7)), dateKey, null);
  });
}

// スタッフを書きかえる。staff は { before: 前の名前（新しい人は null）, name: 新しい名前 } を並べたもの
function saveStaff({ previousNames, staff }) {
  const names = staff.map(({ name }) => name.trim());
  checkNames_(names);
  withLock_(() => {
    const currentNames = readStaff_();
    if (currentNames.join('\n') !== previousNames.join('\n')) {
      throw new Error(`ほかの人がスタッフを変えたようです。${RELOAD_MESSAGE}`);
    }

    const newNames = new Map(staff.flatMap(({ before }, index) => (before ? [[before, names[index]]] : [])));
    renameInMonthSheets_(newNames);
    removeStaffFromMonthSheets_(currentNames.filter((name) => !newNames.has(name) && !names.includes(name)));
    addStaffToMonthSheets_(names);

    // 途中で失敗しても、もう一度保存すれば残りが直るように、設定シートは最後に書く
    const sheet = getSettingSheet_();
    sheet.getRange(2, 1, sheet.getMaxRows() - 1, 1).clearContent();
    addRowsIfNeeded_(sheet, names.length + 1);
    sheet.getRange(2, 1, names.length, 1).setNumberFormat('@').setValues(names.map((name) => [name]));
  });
}

// 入力の確認
function checkMonthKey_(monthKey) {
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(monthKey)) throw new Error('月の形が正しくありません。');
}

function checkNames_(names) {
  if (names.length === 0) throw new Error('スタッフを1人以上入れてください。');
  if (names.includes('')) throw new Error('名前が空のスタッフがいます。');
  // 「=」で始まる文字をマスに書くと、計算式として扱われてしまう
  if (names.some((name) => name.startsWith('='))) throw new Error('名前の最初に「=」は使えません。');
  const duplicate = names.find((name, index) => names.indexOf(name) !== index);
  if (duplicate) throw new Error(`「${duplicate}」が2人います。違う名前にしてください。`);
}

// 同時に保存されても混ざらないように、1つずつ順番に書く
function withLock_(task) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('ほかの人が保存しています。少し待ってから、もう一度押してください。');
  try {
    task();
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

// このスクリプトが付いているスプレッドシートを開く
// 公式の説明では、ウェブアプリで getActiveSpreadsheet は使えないことになっている。使えなくなったら openById に変え、@OnlyCurrentDoc も消す
function getBook_() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  if (!book) throw new Error('スプレッドシートを開けませんでした。コード.gs の getBook_ を直す必要があります。');
  return book;
}

// 「設定」シート。A列にスタッフ、C列とD列に曜日ごとの必要な人数、F列に全員休みの日が入っている
function getSettingSheet_() {
  const book = getBook_();
  const existing = book.getSheetByName(SETTING_SHEET);
  if (existing) return existing;

  const sheet = book.insertSheet(SETTING_SHEET, 0);
  sheet.getRange(1, 1, FIRST_STAFF.length + 1, 1).setNumberFormat('@').setValues([['スタッフ'], ...FIRST_STAFF.map((name) => [name])]);
  sheet.getRange(1, 3, 8, 2).setValues([['曜日', '必要な人数'], ...WEEKDAYS.map((label, weekday) => [label, FIRST_REQUIRED[weekday]])]);
  sheet.getRange(1, CLOSED_COLUMN, sheet.getMaxRows(), 1).setNumberFormat('@');
  sheet.getRange(1, CLOSED_COLUMN).setValue(CLOSED_HEADER);
  sheet.getRange(1, 1, 1, CLOSED_COLUMN).setFontWeight('bold');
  sheet.setFrozenRows(1);
  return sheet;
}

function readStaff_() {
  const sheet = getSettingSheet_();
  const names = sheet.getRange(2, 1, sheet.getMaxRows() - 1, 1).getDisplayValues().map(([name]) => name.trim());
  return [...new Set(names.filter(Boolean))];
}

function readRequired_() {
  return getSettingSheet_().getRange(2, 4, 7, 1).getValues().map(([count]) => Math.max(0, Math.round(Number(count)) || 0));
}

function readClosedTexts_() {
  const sheet = getSettingSheet_();
  return sheet.getRange(2, CLOSED_COLUMN, sheet.getMaxRows() - 1, 1).getDisplayValues().map(([text]) => text.trim()).filter(Boolean);
}

// 日付の順に並べて書く。日付として読めないものは、消さずに最後に残す
function writeClosedDays_(addedDays, removedDays) {
  const texts = readClosedTexts_();
  const dateKeys = new Set([...texts.map(toDateKey_).filter(Boolean), ...addedDays]);
  for (const dateKey of removedDays) dateKeys.delete(dateKey);
  const lines = [...[...dateKeys].sort().map(formatDate_), ...texts.filter((text) => !toDateKey_(text))];

  // この列ができる前に作ったシートには見出しがないので、毎回書く
  const sheet = getSettingSheet_();
  sheet.getRange(1, CLOSED_COLUMN).setValue(CLOSED_HEADER).setFontWeight('bold');
  sheet.getRange(2, CLOSED_COLUMN, sheet.getMaxRows() - 1, 1).clearContent();
  if (lines.length === 0) return;
  addRowsIfNeeded_(sheet, lines.length + 1);
  sheet.getRange(2, CLOSED_COLUMN, lines.length, 1).setNumberFormat('@').setValues(lines.map((line) => [line]));
}

// 月のシートの、全員休みの日の列を灰色にする。もう全員休みでない日の列は、もとの色に戻す
function updateClosedColumns_(sheet, monthKey, closedDays) {
  const days = listDays_(monthKey);
  const [colors] = sheet.getRange(1, 2, 1, days.length).getBackgrounds();
  days.forEach(({ dateKey }, index) => {
    const isPainted = colors[index] === CLOSED_COLOR;
    const isClosed = closedDays.includes(dateKey);
    if (isPainted !== isClosed) paintDay_(sheet, dateKey, isClosed ? CLOSED_COLOR : null);
  });
}

// 色に null を渡すと、色を消す。まだその月のシートがなければ何もしない
function paintDay_(sheet, dateKey, color) {
  if (sheet) sheet.getRange(1, Number(dateKey.slice(8)) + 1, sheet.getMaxRows(), 1).setBackground(color);
}

// 月のシート。「2027-01」のシートの名前は「2027年1月」
function getMonthSheet_(monthKey) {
  return getBook_().getSheetByName(toSheetName_(monthKey));
}

function createMonthSheet_(monthKey) {
  const book = getBook_();
  const laterIndex = book.getSheets().findIndex((sheet) => toMonthKey_(sheet.getName()) > monthKey);
  const sheet = book.insertSheet(toSheetName_(monthKey), laterIndex === -1 ? book.getSheets().length : laterIndex);

  const days = listDays_(monthKey);
  const columnCount = days.length + 2;
  addColumnsIfNeeded_(sheet, columnCount);

  sheet.getRange(1, 1, sheet.getMaxRows(), columnCount).setNumberFormat('@');
  sheet.getRange(1, 1, 1, columnCount)
    .setValues([['名前', ...days.map(({ day, weekday }) => `${day} ${WEEKDAYS[weekday]}`), SUBMIT_HEADER]])
    .setFontColors([['#1f2933', ...days.map(({ weekday }) => ({ 0: '#b3261e', 6: '#1d5fa8' })[weekday] ?? '#1f2933'), '#1f2933']])
    .setFontWeight('bold');
  addMissingRows_(sheet, readStaff_());

  sheet.getRange(2, 2, sheet.getMaxRows() - 1, columnCount - 1).setHorizontalAlignment('center');
  sheet.setColumnWidths(2, columnCount - 1, 40);
  const markRange = sheet.getRange(2, 2, sheet.getMaxRows() - 1, days.length);
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(1);
  sheet.setConditionalFormatRules([
    ['希', '#e8e3f6'],
    ['有', '#d9f0e4'],
  ].map(([text, color]) =>
    SpreadsheetApp.newConditionalFormatRule().whenTextContains(text).setBackground(color).setRanges([markRange]).build()));
  return sheet;
}

// その月のシートにいる人と、1人ずつの休みの希望・出勤・提出したかどうかを返す
// 希望が手で書いてある人は、「済」がなくても提出済みとして扱う
function readPeople_(monthKey) {
  const sheet = getMonthSheet_(monthKey);
  if (!sheet) return [];

  const days = listDays_(monthKey);
  const submittedRows = readSubmittedRows_(sheet, days.length + 2);
  const people = new Map();
  for (const { row, name, cells } of readRows_(sheet, days.length)) {
    if (people.has(name)) continue;
    const person = { name, requests: {}, shifts: {} };
    days.forEach(({ dateKey }, index) => {
      const { isWorking, request } = parseMark_(cells[index]);
      if (isWorking) person.shifts[dateKey] = true;
      if (request) person.requests[dateKey] = request;
    });
    person.isSubmitted = submittedRows.has(row) || Object.keys(person.requests).length > 0;
    people.set(name, person);
  }
  return [...people.values()];
}

// 「提出」の列に何か書いてある行の番号。この列ができる前に作ったシートには、列がないことがある
function readSubmittedRows_(sheet, column) {
  if (sheet.getMaxColumns() < column || sheet.getLastRow() < 2) return new Set();
  const marks = sheet.getRange(2, column, sheet.getLastRow() - 1, 1).getDisplayValues();
  return new Set(marks.flatMap(([text], index) => (text.trim() ? [index + 2] : [])));
}

function markSubmitted_(sheet, monthKey, name) {
  const column = listDays_(monthKey).length + 2;
  addColumnsIfNeeded_(sheet, column);
  sheet.getRange(1, column).setValue(SUBMIT_HEADER).setFontWeight('bold');
  const { row } = readRows_(sheet, 0).find((other) => other.name === name);
  sheet.getRange(row, column).setValue(SUBMIT_MARK).setHorizontalAlignment('center');
}

function readRows_(sheet, dayCount) {
  if (sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, dayCount + 1).getDisplayValues()
    .map(([name, ...cells], index) => ({ row: index + 2, name: name.trim(), cells }))
    .filter(({ name }) => name);
}

function addMissingRows_(sheet, names) {
  const existingNames = readRows_(sheet, 0).map(({ name }) => name);
  const missingNames = names.filter((name) => !existingNames.includes(name));
  if (missingNames.length === 0) return;

  const firstRow = Math.max(sheet.getLastRow(), 1) + 1;
  addRowsIfNeeded_(sheet, firstRow + missingNames.length - 1);
  sheet.getRange(firstRow, 1, missingNames.length, 1).setNumberFormat('@').setValues(missingNames.map((name) => [name]));
}

function addRowsIfNeeded_(sheet, rowCount) {
  const missingRows = rowCount - sheet.getMaxRows();
  if (missingRows > 0) sheet.insertRowsAfter(sheet.getMaxRows(), missingRows);
}

function addColumnsIfNeeded_(sheet, columnCount) {
  const missingColumns = columnCount - sheet.getMaxColumns();
  if (missingColumns > 0) sheet.insertColumnsAfter(sheet.getMaxColumns(), missingColumns);
}

// 意味が変わるマスだけを書きかえる。手で書いたメモなど、決めた文字以外のものは消さない
function updateMarks_(sheet, monthKey, getNextMark) {
  const days = listDays_(monthKey);
  for (const { row, name, cells } of readRows_(sheet, days.length)) {
    const nextCells = cells.map((text, index) => {
      const mark = parseMark_(text);
      const nextMark = getNextMark(name, days[index].dateKey, mark);
      return formatMark_(nextMark) === formatMark_(mark) ? text : formatMark_(nextMark);
    });
    if (nextCells.join('\n') !== cells.join('\n')) sheet.getRange(row, 2, 1, days.length).setValues([nextCells]);
  }
}

// 人が手で書くときに使いそうな、よく似た3種類の丸を全部「出勤」と読む
function parseMark_(text) {
  const request = Object.keys(REQUEST_MARKS).find((type) => text.includes(REQUEST_MARKS[type])) ?? null;
  return { isWorking: /[○◯〇]/.test(text), request };
}

function formatMark_({ isWorking, request }) {
  return (REQUEST_MARKS[request] ?? '') + (isWorking ? '○' : '');
}

// 全部の月のシートの名前を書きかえる。2人分の行が混ざる月が1つでもあれば、何も書かずにやめる
function renameInMonthSheets_(newNames) {
  const changes = getBook_().getSheets()
    .filter((sheet) => toMonthKey_(sheet.getName()))
    .flatMap((sheet) => {
      const rows = readRows_(sheet, 0).map(({ row, name }) => ({ sheet, row, name, newName: newNames.get(name) ?? name }));
      for (const { name, newName } of rows) {
        const isMixed = name !== newName && rows.some((other) => other.name !== name && other.newName === newName);
        if (isMixed) throw new Error(`${sheet.getName()}の表に、別の「${newName}」がいます。違う名前にしてください。`);
      }
      return rows.filter(({ name, newName }) => name !== newName);
    });
  for (const { sheet, row, newName } of changes) sheet.getRange(row, 1).setValue(newName);
}

// 今月からあとのシートに、まだいないスタッフの行を足す。過去の月には、そのときいなかった人を足さない
function addStaffToMonthSheets_(names) {
  for (const { sheet } of listMonthSheetsFromNow_()) addMissingRows_(sheet, names);
}

// 辞めた人の行を、来月からあとのシートから消す。今月のシートからは、何も入っていない行だけを消す
function removeStaffFromMonthSheets_(names) {
  for (const { sheet, monthKey } of listMonthSheetsFromNow_()) {
    const rows = readRows_(sheet, listDays_(monthKey).length)
      .filter(({ name, cells }) => names.includes(name) && (monthKey > getThisMonthKey_() || cells.every((text) => !text)));
    for (const { row } of rows.reverse()) sheet.deleteRow(row);
  }
}

function listMonthSheetsFromNow_() {
  return getBook_().getSheets()
    .map((sheet) => ({ sheet, monthKey: toMonthKey_(sheet.getName()) }))
    .filter(({ monthKey }) => monthKey >= getThisMonthKey_());
}

// 月と日付の形を変える
function getThisMonthKey_() {
  return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM');
}

function toSheetName_(monthKey) {
  const [year, month] = monthKey.split('-').map(Number);
  return `${year}年${month}月`;
}

function toMonthKey_(sheetName) {
  const match = sheetName.match(/^(\d{4})年(\d{1,2})月$/);
  return match ? `${match[1]}-${match[2].padStart(2, '0')}` : '';
}

// 「2027/1/4」や「2027年1月4日」を「2027-01-04」にする。日付として読めなければ空の文字を返す
function toDateKey_(text) {
  const match = text.match(/^(\d{4})\D(\d{1,2})\D(\d{1,2})(?!\d)/);
  return match ? `${match[1]}-${match[2].padStart(2, '0')}-${match[3].padStart(2, '0')}` : '';
}

function formatDate_(dateKey) {
  return dateKey.split('-').map(Number).join('/');
}

function getPreviousMonthKey_(monthKey) {
  const [year, month] = monthKey.split('-').map(Number);
  return month === 1 ? `${year - 1}-12` : `${year}-${String(month - 1).padStart(2, '0')}`;
}

function listDays_(monthKey) {
  const [year, month] = monthKey.split('-').map(Number);
  const lastDay = new Date(year, month, 0).getDate();
  return Array.from({ length: lastDay }, (_, index) => ({
    day: index + 1,
    dateKey: `${monthKey}-${String(index + 1).padStart(2, '0')}`,
    weekday: new Date(year, month - 1, index + 1).getDay(),
  }));
}
