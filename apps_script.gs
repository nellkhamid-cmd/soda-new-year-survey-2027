/*
 * Веб-приложение для приёма ответов анкеты СОДА.
 * 1. Создайте проект на script.google.com и вставьте этот файл.
 * 2. Заполните SPREADSHEET_ID. Для CRM и почты заполните нужные настройки ниже.
 * 3. Deploy → New deployment → Web app → Execute as: Me → Who has access: Anyone.
 * 4. URL веб-приложения вставьте в CONFIG.endpoint в index.html.
 */
const CONFIG = {
  SPREADSHEET_ID: '',
  SHEET_NAME: 'Ответы',

  // Необязательно: URL обработчика CRM, принимающего POST с JSON.
  CRM_WEBHOOK_URL: '',
  CRM_HEADERS: {},

  // Необязательно: адрес руководителя для уведомления о каждой анкете.
  EMAIL_TO: '',
  EMAIL_SUBJECT: 'Новый новогодний опрос — СОДА'
};

const HEADERS = [
  'Дата и время', 'Контактное лицо', 'Должность', 'Застройщик', 'Город',
  'Проект / ЖК', 'Оценка (вопрос 6)',
  'Количество заявок', 'Качество заявок (доля целевых)',
  'Скорость реакции и удобство коммуникации', 'Отчётность',
  'Креативы и рекламные материалы', 'Проактивность',
  'Взаимодействие с отделом продаж',
  'Что ценно', 'Что ценно — своё', 'Что запомнилось',
  'Что мешало', 'Что мешало — своё',
  'Текст уточняющего вопроса', 'Ответ на уточняющий вопрос',
  'Задачи на 2027', 'Задачи на 2027 — своё', 'Обсудить итоги',
  'Страница', 'utm_source', 'utm_medium', 'utm_campaign', 'utm_content', 'utm_term'
];

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const data = JSON.parse(e.postData.contents);
    const row = buildRow(data);
    appendResponse(row);
    sendToCrm(data);
    sendEmail(data);
    return jsonResponse({ ok: true });
  } catch (error) {
    console.error(error);
    return jsonResponse({ ok: false, error: error.message });
  } finally {
    lock.releaseLock();
  }
}

function appendResponse(row) {
  const spreadsheet = CONFIG.SPREADSHEET_ID
    ? SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();

  if (!spreadsheet) throw new Error('Укажите SPREADSHEET_ID в CONFIG');

  const sheet = spreadsheet.getSheetByName(CONFIG.SHEET_NAME)
    || spreadsheet.insertSheet(CONFIG.SHEET_NAME);

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }

  sheet.appendRow(row);
}

function buildRow(data) {
  const list = value => Array.isArray(value) ? value.join('; ') : (value || '');
  return [
    new Date(), data.contact_name, data.position, data.developer, data.city,
    data.project, data.recommend_score,
    data.leads_quantity, data.leads_quality, data.communication, data.reporting,
    data.creatives, data.proactivity, data.sales_team,
    list(data.valuable), data.valuable_other, data.memorable,
    list(data.obstacles), data.obstacles_other,
    data.followup_question, data.followup_answer,
    list(data.plans), data.plans_other, data.discuss,
    data.page, data.utm_source, data.utm_medium, data.utm_campaign,
    data.utm_content, data.utm_term
  ];
}

function sendToCrm(data) {
  if (!CONFIG.CRM_WEBHOOK_URL) return;
  const response = UrlFetchApp.fetch(CONFIG.CRM_WEBHOOK_URL, {
    method: 'post',
    contentType: 'application/json',
    headers: CONFIG.CRM_HEADERS,
    payload: JSON.stringify(data),
    muteHttpExceptions: true
  });
  if (response.getResponseCode() >= 300) {
    throw new Error('CRM вернула HTTP ' + response.getResponseCode());
  }
}

function sendEmail(data) {
  if (!CONFIG.EMAIL_TO) return;
  const row = buildRow(data);
  const body = HEADERS.map((header, index) => header + ': ' + (row[index] || '')).join('\n\n');
  MailApp.sendEmail({
    to: CONFIG.EMAIL_TO,
    subject: CONFIG.EMAIL_SUBJECT + ' — ' + (data.developer || 'без застройщика'),
    body: body
  });
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
