/**
 * スプレッドシートの読み書きと、入力の確認だけをする。シフトの計算と画面は index.html にある。
 * 名前の最後が _ の関数は、画面から呼べない（GAS の決まり）。
 *
 * 次の行は、このスクリプトが触れるファイルを、このスプレッドシートだけに限る設定。
 * @OnlyCurrentDoc
 */

// デフォルト設定を入れるシート。まだ何も保存していない月は、ここの中身を使う
const TEMPLATE_SHEET = '設定';
const WEEKDAYS = ['日', '月', '火', '水', '木', '金', '土'];

// 「設定」シートを初めて作るときに入れる仮の中身。FIRST_COUNTS は日曜から土曜の順で、下限と上限の両方に使う
const FIRST_STAFF = ['Aさん', 'Bさん', 'Cさん', 'Dさん', 'Eさん', 'Fさん', 'Gさん'];
const FIRST_COUNTS = [0, 3, 3, 4, 3, 3, 3];

// 希望を、マスに書くときの文字。work は、必ず出勤する日
const REQUEST_MARKS = { off: '希', paid: '有', work: '出' };

// スタッフごとの3連勤のルールを、マスに書くときの文字。normal は月に1回まで、repeat は何回でもOK、none は3連勤しない
const STREAK_MARKS = { normal: '', repeat: '何回でもOK', none: 'しない' };

// 希望を提出した人の「提出」のマスに書く文字
const SUBMIT_MARK = '済';

// シートの見出し。「設定」シートと月のシートで、同じ見出しを使う
const SUBMIT_HEADER = '提出';
const STAFF_HEADERS = ['最低出勤日数', '3連勤のルール'];
const LIMIT_HEADERS = ['曜日', '下限', '上限'];
const CLOSED_HEADER = '全員休みの日';

// 「設定」シートの列の番号。A列はスタッフの名前
const TEMPLATE_COLUMNS = { staffSetting: 2, limits: 5 };

// 月のシートで、全員休みの日の列に付ける色
const CLOSED_COLOR = '#e2e6ec';

const RELOAD_MESSAGE = 'ページを開き直して、もう一度やってください。';

// アプリの URL を開いたときに画面を返す。viewport は index.html に書いても効かないので、ここで付ける
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('シフト管理')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// その月の、設定と表を返す
function loadMonth(monthKey) {
  checkMonthKey_(monthKey);
  return readMonth_(monthKey);
}

// 1人分の、その月の希望だけを書きかえて、提出済みにする。allClosedDays は、その月の全員休みの日（日曜と祝日も入る）
function saveRequests({ monthKey, name, requests, allClosedDays }) {
  checkMonthKey_(monthKey);
  checkDates_(monthKey, Object.keys(requests));
  withLock_(() => {
    checkKnownNames_(monthKey, [name]);
    const sheet = openMonthSheet_(monthKey);
    updateMarks_(sheet, monthKey, (rowName, dateKey, mark) =>
      rowName === name ? { ...mark, request: requests[dateKey] in REQUEST_MARKS ? requests[dateKey] : null } : mark);
    markSubmitted_(sheet, monthKey, name);
    updateClosedColumns_(sheet, monthKey, allClosedDays);
  });
}

// その月の出勤（○）だけを書きかえる。希望は、書く直前のシートの中身をそのまま残す
function saveShifts({ monthKey, shifts, allClosedDays }) {
  checkMonthKey_(monthKey);
  checkDates_(monthKey, Object.values(shifts).flat());
  withLock_(() => {
    checkKnownNames_(monthKey, Object.keys(shifts));
    const sheet = openMonthSheet_(monthKey);
    updateMarks_(sheet, monthKey, (rowName, dateKey, mark) =>
      ({ ...mark, isWorking: Boolean(shifts[rowName]?.includes(dateKey)) }));
    updateClosedColumns_(sheet, monthKey, allClosedDays);
  });
}

// その月のスタッフと設定を書きかえる。staff の before は前の名前（新しい人は null）、previous は画面が読み込んだときの設定
// closedDays は日曜と祝日のほかに全員休みにした日、allClosedDays は日曜と祝日も入れたもの
function saveSetting({ monthKey, staff, limits, closedDays, previous, allClosedDays }) {
  checkMonthKey_(monthKey);
  const newStaff = staff.map(({ before, ...person }) => ({ ...person, name: person.name.trim() }));
  checkSetting_(newStaff, limits);
  checkDates_(monthKey, closedDays);

  withLock_(() => {
    const { setting } = readMonth_(monthKey);
    if (toComparableText_(setting) !== toComparableText_(previous)) throw new Error(`ほかの人が設定を変えたようです。${RELOAD_MESSAGE}`);

    const newNames = new Map(staff.flatMap(({ before }, index) => (before ? [[before, newStaff[index].name]] : [])));
    const keptNames = staff.map(({ before }, index) => before ?? newStaff[index].name);
    const removedNames = setting.staff.map(({ name }) => name).filter((name) => !keptNames.includes(name));
    const findRenames = () => findRenames_(newNames, monthKey, removedNames);
    // 名前が混ざるときは、ここでエラーになる。シートを作ったり書いたりする前に調べる
    findRenames();

    // 名前を変えたあとだと、削除する人と同じ名前になった人を見分けられないので、先に行を調べておく
    const sheet = openMonthSheet_(monthKey);
    const removedRows = readStaffRows_(sheet).filter(({ name }) => removedNames.includes(name)).map(({ row }) => row);
    for (const { target, row, newName } of findRenames()) target.getRange(row, 1).setValue(newName);
    for (const row of removedRows.reverse()) deleteStaffRow_(sheet, monthKey, row);

    addMissingRows_(sheet, newStaff.map(({ name }) => name));
    writeMonthSetting_(sheet, monthKey, { staff: newStaff, limits, closedDays });
    updateClosedColumns_(sheet, monthKey, allClosedDays);
  });
}

// デフォルト設定を書きかえる。もうシートがある月の設定は変えない
function saveTemplate({ staff, limits }) {
  const newStaff = staff.map((person) => ({ ...person, name: person.name.trim() }));
  checkSetting_(newStaff, limits);
  withLock_(() => writeTemplate_(getTemplateSheet_(), { staff: newStaff, limits }));
}

// 入力の確認
function checkMonthKey_(monthKey) {
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(monthKey)) throw new Error('月の形が正しくありません。');
}

function checkDates_(monthKey, dateKeys) {
  const monthDateKeys = listDateKeys_(monthKey);
  if (!dateKeys.every((dateKey) => monthDateKeys.includes(dateKey))) throw new Error(`その月の表にない日付が入っています。${RELOAD_MESSAGE}`);
}

// 日付の列がずれたまま読み書きすると、違う日の希望やシフトになってしまうので、見出しが合わないシートは使わない
function checkMonthHeaders_(monthKey, headers) {
  const [firstDay] = listDays_(monthKey);
  const isSame = (column, header) => (headers[column - 1] ?? '').trim() === header;
  if (isSame(firstDay.column, firstDay.header) && isSame(getMonthColumns_(monthKey).submit, SUBMIT_HEADER)) return;
  const sheetName = toSheetName_(monthKey);
  throw new Error(`「${sheetName}」のシートは、日付の並び方がアプリと合いません。週で区切る前に作ったシートなら、シートの名前を「${sheetName}（前の形）」に変えると、新しいシートを作れるようになります。`);
}

function checkKnownNames_(monthKey, names) {
  const knownNames = readMonth_(monthKey).setting.staff.map(({ name }) => name);
  const unknownName = names.find((name) => !knownNames.includes(name));
  if (unknownName) throw new Error(`「${unknownName}」が見つかりません。${RELOAD_MESSAGE}`);
}

function checkSetting_(staff, limits) {
  checkNames_(staff.map(({ name }) => name));
  const isCount = (count) => Number.isInteger(count) && count >= 0;
  if (!staff.every(({ minDays }) => isCount(minDays))) throw new Error('最低出勤日数は、0以上の数字で入れてください。');
  if (!staff.every(({ streakRule }) => streakRule in STREAK_MARKS)) throw new Error(`3連勤のルールを読み取れません。${RELOAD_MESSAGE}`);
  const isValid = limits.length === WEEKDAYS.length && limits.every(({ min, max }) => isCount(min) && isCount(max) && min <= max);
  if (!isValid) throw new Error('出勤人数の下限と上限は、0以上の数字で、下限が上限より大きくならないように入れてください。');
}

function checkNames_(names) {
  if (names.length === 0) throw new Error('スタッフを1人以上入れてください。');
  if (names.includes('')) throw new Error('名前が空のスタッフがいます。');
  // 「=」で始まる文字をマスに書くと、計算式として扱われてしまう
  if (names.some((name) => name.startsWith('='))) throw new Error('名前の最初に「=」は使えません。');
  const duplicate = names.find((name, index) => names.indexOf(name) !== index);
  if (duplicate) throw new Error(`「${duplicate}」が2人います。違う名前にしてください。`);
}

// 2つの設定が同じかどうかを、並び順の違いを気にせずに比べるための文字にする
function toComparableText_({ staff, limits, closedDays }) {
  return JSON.stringify([
    staff.map(({ name, minDays, streakRule }) => [name, minDays, streakRule].join('\n')).sort(),
    limits.map(({ min, max }) => [min, max]),
    [...closedDays].sort(),
  ]);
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

// デフォルト設定のシート。A〜C列にスタッフ、E〜G列に曜日ごとの出勤人数の下限と上限が入っている
function getTemplateSheet_() {
  const book = getBook_();
  const existing = book.getSheetByName(TEMPLATE_SHEET);
  if (existing) return existing;

  const sheet = book.insertSheet(TEMPLATE_SHEET, 0);
  writeTemplate_(sheet, {
    staff: FIRST_STAFF.map((name) => ({ name, minDays: 0, streakRule: 'normal' })),
    limits: FIRST_COUNTS.map((count) => ({ min: count, max: count })),
  });
  sheet.setFrozenRows(1);
  return sheet;
}

function readTemplate_() {
  const rows = readTexts_(getTemplateSheet_()).slice(1);
  return readSetting_(rows, TEMPLATE_COLUMNS);
}

// 減らした人の行が残らないように、全部消してから書く
function writeTemplate_(sheet, { staff, limits }) {
  sheet.getRange(1, 1, sheet.getMaxRows(), TEMPLATE_COLUMNS.limits + LIMIT_HEADERS.length - 1).clearContent();
  sheet.getRange(1, 1).setValue('スタッフ').setFontWeight('bold');
  addMissingRows_(sheet, staff.map(({ name }) => name));
  writeStaffSetting_(sheet, TEMPLATE_COLUMNS.staffSetting, staff);
  writeLimits_(sheet, TEMPLATE_COLUMNS.limits, limits);
}

// 月のシート。「2027-01」のシートの名前は「2027年1月」
function getMonthSheet_(monthKey) {
  return getBook_().getSheetByName(toSheetName_(monthKey));
}

// 月のシートの列の番号。最後の日付の右に、提出、スタッフの設定、曜日ごとの人数、全員休みの日の順に並べる
function getMonthColumns_(monthKey) {
  const lastDay = listDays_(monthKey).length + 1;
  return { submit: lastDay + 1, staffSetting: lastDay + 2, limits: lastDay + 5, closedDays: lastDay + 9 };
}

// その月の設定と、1人ずつの希望・出勤・提出したかどうかを返す。まだシートがない月は、デフォルト設定を返す
// 希望が手で書いてある人は、「済」がなくても提出済みとして扱う
function readMonth_(monthKey) {
  const sheet = getMonthSheet_(monthKey);
  if (!sheet) return { setting: { ...readTemplate_(), closedDays: [], isDefault: true }, people: [] };

  const columns = getMonthColumns_(monthKey);
  const days = listDays_(monthKey);
  const [headers, ...rows] = readTexts_(sheet);
  checkMonthHeaders_(monthKey, headers);
  const people = pickStaffRows_(rows).map(({ name, cells }) => {
    const person = { name, requests: {}, shifts: {} };
    days.forEach(({ column, dateKey }) => {
      const { isWorking, request } = parseMark_(cells[column - 1] ?? '');
      if (isWorking) person.shifts[dateKey] = true;
      if (request) person.requests[dateKey] = request;
    });
    const isMarked = Boolean((cells[columns.submit - 1] ?? '').trim());
    return { ...person, isSubmitted: isMarked || Object.keys(person.requests).length > 0 };
  });

  const monthDateKeys = listDateKeys_(monthKey);
  const closedDays = rows.map((cells) => toDateKey_(cells[columns.closedDays - 1] ?? '')).filter((dateKey) => monthDateKeys.includes(dateKey));
  return {
    setting: { ...readSetting_(rows, columns), closedDays: [...new Set(closedDays)].sort(), isDefault: false },
    people,
  };
}

// 書きこむ月のシートを開く。まだなければ、デフォルト設定を写して作る
function openMonthSheet_(monthKey) {
  return getMonthSheet_(monthKey) ?? createMonthSheet_(monthKey, { ...readTemplate_(), closedDays: [] });
}

function createMonthSheet_(monthKey, setting) {
  const book = getBook_();
  const laterIndex = book.getSheets().findIndex((sheet) => toMonthKey_(sheet.getName()) > monthKey);
  const sheet = book.insertSheet(toSheetName_(monthKey), laterIndex === -1 ? book.getSheets().length : laterIndex);

  const days = listDays_(monthKey);
  const { submit, closedDays } = getMonthColumns_(monthKey);
  addColumnsIfNeeded_(sheet, closedDays);
  sheet.getRange(1, 1, sheet.getMaxRows(), submit).setNumberFormat('@');
  sheet.getRange(1, 1, 1, submit)
    .setValues([['名前', ...days.map(({ header }) => header), SUBMIT_HEADER]])
    .setFontColors([['#1f2933', ...days.map(({ weekday }) => ({ 0: '#b3261e', 6: '#1d5fa8' })[weekday] ?? '#1f2933'), '#1f2933']])
    .setFontWeight('bold');
  addMissingRows_(sheet, setting.staff.map(({ name }) => name));
  writeMonthSetting_(sheet, monthKey, setting);

  sheet.getRange(2, 2, sheet.getMaxRows() - 1, submit - 1).setHorizontalAlignment('center');
  sheet.setColumnWidths(2, submit - 1, 40);
  // 「11/29 日」のように見出しが長い、前後の月の日だけ広げる
  for (const { column } of days.filter(({ header }) => header.includes('/'))) sheet.setColumnWidth(column, 60);
  const markRange = sheet.getRange(2, 2, sheet.getMaxRows() - 1, days.length);
  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(1);
  sheet.setConditionalFormatRules([
    ['希', '#e8e3f6'],
    ['有', '#d9f0e4'],
    ['出', '#ffdfba'],
  ].map(([text, color]) =>
    SpreadsheetApp.newConditionalFormatRule().whenTextContains(text).setBackground(color).setRanges([markRange]).build()));
  return sheet;
}

function writeMonthSetting_(sheet, monthKey, { staff, limits, closedDays }) {
  const columns = getMonthColumns_(monthKey);
  writeStaffSetting_(sheet, columns.staffSetting, staff);
  writeLimits_(sheet, columns.limits, limits);
  writeClosedDays_(sheet, columns.closedDays, monthKey, closedDays);
}

// 見出しの下の行から、スタッフの設定と、曜日ごとの下限と上限を読む。日曜はいつも全員休みなので、シートには書いてない
function readSetting_(rows, columns) {
  const staff = pickStaffRows_(rows).map(({ name, cells }) => ({
    name,
    minDays: toCount_(cells[columns.staffSetting - 1] ?? ''),
    streakRule: parseStreakRule_(cells[columns.staffSetting] ?? ''),
  }));
  const limits = WEEKDAYS.map((label) => {
    const cells = rows.find((other) => (other[columns.limits - 1] ?? '').trim() === label) ?? [];
    const min = toCount_(cells[columns.limits] ?? '');
    return { min, max: Math.max(min, toCount_(cells[columns.limits + 1] ?? '')) };
  });
  return { staff, limits };
}

// 前は「3連勤は何回でもOK」の人に「○」を付けていたので、「○」も「何回でもOK」として読む
function parseStreakRule_(text) {
  if (text.includes(STREAK_MARKS.none)) return 'none';
  return text.includes('何回でも') || hasCircle_(text) ? 'repeat' : 'normal';
}

// 最低出勤日数が0の人と、3連勤のルールが通常（月に1回まで）の人は、空白にする
function writeStaffSetting_(sheet, column, staff) {
  sheet.getRange(1, column, 1, STAFF_HEADERS.length).setValues([STAFF_HEADERS]).setFontWeight('bold');
  for (const { row, name } of readStaffRows_(sheet)) {
    const person = staff.find((other) => other.name === name);
    if (person) sheet.getRange(row, column, 1, 2).setValues([[person.minDays || '', STREAK_MARKS[person.streakRule]]]);
  }
}

function writeLimits_(sheet, column, limits) {
  const lines = WEEKDAYS.map((label, weekday) => [label, limits[weekday].min, limits[weekday].max]).slice(1);
  addRowsIfNeeded_(sheet, lines.length + 1);
  sheet.getRange(1, column, lines.length + 1, LIMIT_HEADERS.length).setValues([LIMIT_HEADERS, ...lines]);
  sheet.getRange(1, column, 1, LIMIT_HEADERS.length).setFontWeight('bold');
}

// 全員休みの日を「2027/1/4」の形で下に並べる。その月の日付として読めないものは、消さずに最後に残す
function writeClosedDays_(sheet, column, monthKey, closedDays) {
  const range = sheet.getRange(2, column, sheet.getMaxRows() - 1, 1);
  const monthDateKeys = listDateKeys_(monthKey);
  const otherTexts = range.getDisplayValues().map(([text]) => text.trim())
    .filter((text) => text && !monthDateKeys.includes(toDateKey_(text)));
  const lines = [...[...closedDays].sort().map(formatDate_), ...otherTexts];

  sheet.getRange(1, column).setValue(CLOSED_HEADER).setFontWeight('bold');
  range.clearContent();
  if (lines.length === 0) return;
  addRowsIfNeeded_(sheet, lines.length + 1);
  sheet.getRange(2, column, lines.length, 1).setNumberFormat('@').setValues(lines.map((line) => [line]));
}

// 月のシートの、全員休みの日の列を灰色にする。もう全員休みでない日の列は、もとの色に戻す
function updateClosedColumns_(sheet, monthKey, allClosedDays) {
  const days = listDays_(monthKey);
  const [colors] = sheet.getRange(1, 2, 1, days.length).getBackgrounds();
  days.forEach(({ column, dateKey }, index) => {
    const isPainted = colors[index] === CLOSED_COLOR;
    const isClosed = allClosedDays.includes(dateKey);
    // null を渡すと、色が消える
    if (isPainted !== isClosed) sheet.getRange(1, column, sheet.getMaxRows(), 1).setBackground(isClosed ? CLOSED_COLOR : null);
  });
}

function markSubmitted_(sheet, monthKey, name) {
  const { row } = readStaffRows_(sheet).find((other) => other.name === name);
  sheet.getRange(row, getMonthColumns_(monthKey).submit).setValue(SUBMIT_MARK);
}

function readTexts_(sheet) {
  return sheet.getDataRange().getDisplayValues();
}

function readStaffRows_(sheet) {
  return pickStaffRows_(readTexts_(sheet).slice(1));
}

// 見出しの下の行から、A列に名前がある行を選ぶ。同じ名前が2行あるときは、上の行だけを使う
function pickStaffRows_(rows) {
  const staffRows = rows.map((cells, index) => ({ row: index + 2, name: cells[0].trim(), cells })).filter(({ name }) => name);
  return staffRows.filter(({ name }, index) => staffRows.findIndex((other) => other.name === name) === index);
}

// 右にある曜日ごとの人数は、スタッフの行とは関係なく並んでいるので、スタッフの行の下に詰めて足す
function addMissingRows_(sheet, names) {
  const staffRows = readStaffRows_(sheet);
  const missingNames = names.filter((name) => !staffRows.some((other) => other.name === name));
  if (missingNames.length === 0) return;

  const firstRow = Math.max(1, ...staffRows.map(({ row }) => row)) + 1;
  addRowsIfNeeded_(sheet, firstRow + missingNames.length - 1);
  sheet.getRange(firstRow, 1, missingNames.length, 1).setNumberFormat('@').setValues(missingNames.map((name) => [name]));
}

// 行ごと消すと、右にある曜日ごとの人数まで消えるので、スタッフのマスだけを消して上に詰める
function deleteStaffRow_(sheet, monthKey, row) {
  const columnCount = getMonthColumns_(monthKey).staffSetting + STAFF_HEADERS.length - 1;
  sheet.getRange(row, 1, 1, columnCount).deleteCells(SpreadsheetApp.Dimension.ROWS);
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
  for (const { row, name, cells } of readStaffRows_(sheet)) {
    const texts = days.map(({ column }) => cells[column - 1] ?? '');
    const nextTexts = texts.map((text, index) => {
      const mark = parseMark_(text);
      const nextMark = getNextMark(name, days[index].dateKey, mark);
      return formatMark_(nextMark) === formatMark_(mark) ? text : formatMark_(nextMark);
    });
    if (nextTexts.join('\n') !== texts.join('\n')) sheet.getRange(row, 2, 1, days.length).setValues([nextTexts]);
  }
}

function parseMark_(text) {
  const request = Object.keys(REQUEST_MARKS).find((type) => text.includes(REQUEST_MARKS[type])) ?? null;
  return { isWorking: hasCircle_(text), request };
}

function formatMark_({ isWorking, request }) {
  return (REQUEST_MARKS[request] ?? '') + (isWorking ? '○' : '');
}

// 人が手で書くときに使いそうな、よく似た3種類の丸を全部同じものとして読む
function hasCircle_(text) {
  return /[○◯〇]/.test(text);
}

// 手で「１５」や「15日」と書いてあっても、15 と読む。数字がなければ0にする
function toCount_(text) {
  return Number(text.normalize('NFKC').match(/\d+/)?.[0] ?? 0);
}

// 名前を変えるマスを、「設定」シートと全部の月のシートから探す。1つの表に同じ名前が2人できるときはエラーにする
function findRenames_(newNames, monthKey, removedNames) {
  const monthSheets = getBook_().getSheets().filter((sheet) => toMonthKey_(sheet.getName()));
  return [getTemplateSheet_(), ...monthSheets].flatMap((target) => {
    const isSavingMonth = target.getName() === toSheetName_(monthKey);
    const rows = readStaffRows_(target)
      .filter(({ name }) => !isSavingMonth || !removedNames.includes(name))
      .map(({ row, name }) => ({ target, row, name, newName: newNames.get(name) ?? name }));
    for (const { name, newName } of rows) {
      const isMixed = name !== newName && rows.some((other) => other.name !== name && other.newName === newName);
      if (isMixed) throw new Error(`「${target.getName()}」のシートに、別の「${newName}」がいます。違う名前にしてください。`);
    }
    return rows.filter(({ name, newName }) => name !== newName);
  });
}

// 月と日付の形を変える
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
  const match = text.trim().match(/^(\d{4})\D(\d{1,2})\D(\d{1,2})(?!\d)/);
  return match ? `${match[1]}-${match[2].padStart(2, '0')}-${match[3].padStart(2, '0')}` : '';
}

function formatDate_(dateKey) {
  return dateKey.split('-').map(Number).join('/');
}

// その月の表に入る日付を全部並べる。週の途中で切らないので、前後の月の日も入る（2026年12月は 11/29〜1/2）
// column は月のシートの列の番号、header はその列の見出し。ほかの月の日だけ「11/29 日」の形にする
function listDays_(monthKey) {
  const [year, month] = monthKey.split('-').map(Number);
  const days = [];
  const date = new Date(year, month - 1, getStartDay_(year, month));
  const lastDate = new Date(year, month, getStartDay_(year, month + 1) - 1);
  for (; date <= lastDate; date.setDate(date.getDate() + 1)) {
    const [dateMonth, day, weekday] = [date.getMonth() + 1, date.getDate(), date.getDay()];
    days.push({
      column: days.length + 2,
      dateKey: [date.getFullYear(), dateMonth, day].map((number) => String(number).padStart(2, '0')).join('-'),
      weekday,
      header: `${dateMonth === month ? '' : `${dateMonth}/`}${day} ${WEEKDAYS[weekday]}`,
    });
  }
  return days;
}

function listDateKeys_(monthKey) {
  return listDays_(monthKey).map(({ dateKey }) => dateKey);
}

// その月の表が始まる日曜が何日かを返す。index.html の getStartDay と同じ計算なので、変えるときは両方を直す
// 2つの月にまたがる週は、日曜から土曜の7日のうち、日数が多いほうの月に入れる。これは、真ん中の水曜がある月と同じになる
function getStartDay_(year, month) {
  const firstWednesday = 1 + (10 - new Date(year, month - 1, 1).getDay()) % 7;
  return firstWednesday - 3;
}
