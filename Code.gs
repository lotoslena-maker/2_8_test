const SETTINGS = {
  spreadsheet: 'QUIZ_SPREADSHEET_ID',
  bank: 'Запитання 2.1',
  results: 'Результати 2.1',
  letters: ['A', 'B', 'C'],
  bankHeaders: ['Код', 'Заняття', 'Запитання', 'Варіант A', 'Варіант B', 'Варіант C', 'Правильний варіант']
};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Основи баз даних · Лекція 2.1')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(event) {
  let response;
  try {
    if (event.postData.length > 4096) throw new Error('Завеликий запит.');
    response = saveAttempt(JSON.parse(event.postData.contents));
  } catch (error) {
    console.error(error.message);
    response = { ok: false };
  }
  return ContentService.createTextOutput(JSON.stringify(response))
    .setMimeType(ContentService.MimeType.JSON);
}

function setupQuiz_() {
  const properties = PropertiesService.getScriptProperties();
  const configuredId = properties.getProperty(SETTINGS.spreadsheet);
  const spreadsheet = configuredId
    ? SpreadsheetApp.openById(configuredId)
    : SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) throw new Error('Укажіть QUIZ_SPREADSHEET_ID у властивостях скрипту.');

  const quiz = quizData_();
  const bank = prepareSheet_(spreadsheet, SETTINGS.bank, SETTINGS.bankHeaders);
  const columns = SETTINGS.bankHeaders.length - 1;
  const rows = bank.getRange(2, 1, quiz.length, columns);
  const values = bankRows_(quiz);
  const existing = rows.getDisplayValues();
  if (existing.some(row => row.some(Boolean)) && JSON.stringify(existing) !== JSON.stringify(values)) {
    throw new Error('Перевірте наявні запитання на вкладці «Запитання 2.1».');
  }
  rows.setNumberFormat('@').setValues(values).setWrap(true).setVerticalAlignment('top');
  bank.setColumnWidths(3, 4, 280);
  bank.setColumnWidth(7, 160);
  bank.getRange(2, columns + 1, quiz.length, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(SETTINGS.letters, true).setAllowInvalid(false).build()
  );

  const results = prepareSheet_(spreadsheet, SETTINGS.results, [
    'Дата й час', 'Номер групи', 'Прізвище', 'Ім’я',
    ...quiz.map((_, index) => `Відповідь ${index + 1}`), 'Бал', 'Код спроби'
  ]);
  results.setColumnWidth(1, 160);
  results.setColumnWidths(5, quiz.length, 185);
  properties.setProperty(SETTINGS.spreadsheet, spreadsheet.getId());
  SpreadsheetApp.flush();
}

function saveAttempt(payload) {
  const quiz = quizData_();
  if (!payload || typeof payload.id !== 'string' || !/^[0-9a-f]{32}$/.test(payload.id) ||
      !Array.isArray(payload.answers) || payload.answers.length !== quiz.length ||
      !payload.answers.every(answer => SETTINGS.letters.includes(answer))) {
    throw new Error('Некоректні дані спроби.');
  }

  const identity = [
    validateText_(payload.group, 40),
    validateText_(payload.surname, 100),
    validateText_(payload.givenName, 100)
  ];
  const sheetId = PropertiesService.getScriptProperties().getProperty(SETTINGS.spreadsheet);
  if (!sheetId) throw new Error('Тест не налаштовано.');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const spreadsheet = SpreadsheetApp.openById(sheetId);
    const results = spreadsheet.getSheetByName(SETTINGS.results);
    const lastRow = results.getLastRow();
    const idColumn = 1 + identity.length + quiz.length + 2;
    if (lastRow > 1) {
      const previous = results.getRange(2, idColumn, lastRow - 1, 1)
        .createTextFinder(payload.id).matchEntireCell(true).findNext();
      if (previous) return { ok: true, score: previous.offset(0, -1).getValue() };
    }

    const bank = spreadsheet.getSheetByName(SETTINGS.bank);
    const catalog = bank.getRange(2, 1, quiz.length, SETTINGS.bankHeaders.length).getDisplayValues();
    const bankRows = bankRows_(quiz);
    const key = catalog.map(row => row[row.length - 1]);
    if (!key.every(letter => SETTINGS.letters.includes(letter)) ||
        JSON.stringify(catalog.map(row => row.slice(0, -1))) !== JSON.stringify(bankRows)) {
      throw new Error('Перевірте запитання й правильні варіанти в таблиці.');
    }

    const score = payload.answers.filter((answer, index) => answer === key[index]).length;
    const answers = payload.answers.map((letter, index) => {
      const selected = SETTINGS.letters.indexOf(letter);
      return `${letter} · ${bankRows[index][selected + 3]}`;
    });
    const row = [new Date(), ...identity.map(safeCell_), ...answers, score, payload.id];
    const nextRow = lastRow + 1;
    if (nextRow > results.getMaxRows()) results.insertRowsAfter(lastRow, 100);
    results.getRange(nextRow, 2, 1, identity.length + quiz.length).setNumberFormat('@');
    results.getRange(nextRow, idColumn).setNumberFormat('@');
    results.getRange(nextRow, 1).setNumberFormat('dd.mm.yyyy hh:mm:ss');
    results.getRange(nextRow, 1, 1, row.length).setValues([row]).setWrap(true);
    SpreadsheetApp.flush();
    return { ok: true, score };
  } finally {
    lock.releaseLock();
  }
}

function quizData_() {
  const content = HtmlService.createHtmlOutputFromFile('index').getContent();
  const match = content.match(/<script id="quiz-data" type="application\/json">([\s\S]*?)<\/script>/);
  if (!match) throw new Error('У файлі index немає запитань.');
  return JSON.parse(match[1]);
}

function bankRows_(quiz) {
  return quiz.map(({ id, lesson, prompt, options }) => [
    id, lesson, prompt.replace(/`/g, ''), ...options.map(option => option.replace(/`/g, ''))
  ]);
}

function prepareSheet_(spreadsheet, name, headers) {
  const sheet = spreadsheet.getSheetByName(name) || spreadsheet.insertSheet(name);
  const range = sheet.getRange(1, 1, 1, headers.length);
  if (sheet.getLastRow() && JSON.stringify(range.getDisplayValues()[0]) !== JSON.stringify(headers)) {
    throw new Error(`Вкладка «${name}» має інші заголовки.`);
  }
  range.setValues([headers]).setFontWeight('bold').setBackground('#e9f3e9').setFontColor('#172c28');
  sheet.setFrozenRows(1);
  return sheet;
}

function validateText_(value, maxLength) {
  if (typeof value !== 'string') throw new Error('Заповніть дані слухача.');
  const text = value.trim();
  if (!text || text.length > maxLength || /[\u0000-\u001f\u007f]/.test(text)) {
    throw new Error('Некоректні дані слухача.');
  }
  return text;
}

function safeCell_(text) {
  return /^[=+\-@']/.test(text) ? `'${text}` : text;
}
