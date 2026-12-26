/**
 * Telegram-бот: каждый присланный email попадает на лист «Задача 2» этой таблицы.
 * Токен хранится в свойствах скрипта, а не в коде: копия таблицы его не раскроет.
 * Настройка делается через меню «Бот» в самой таблице.
 */
const SHEET_1 = 'Задание №1';
const SHEET_2 = 'Задача 2';
const TIMEZONE = 'Europe/Moscow';
const EMAIL_RE = /[\p{L}\p{N}_][\p{L}\p{N}._%+-]*@(?:[\p{L}\p{N}-]+\.)+\p{L}[\p{L}\p{N}-]+/gu;

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Бот')
    .addItem('1. Подготовить листы', 'setupSheets')
    .addItem('2. Подключить бота', 'connectBot')
    .addItem('3. Проверить подключение', 'checkBot')
    .addSeparator()
    .addItem('Запасной режим: опрос раз в минуту', 'enablePolling')
    .addToUi();
}

/* ---------- Настройка ---------- */

function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());

  if (!ss.getSheetByName(SHEET_1)) {
    const s = ss.insertSheet(SHEET_1, 0);
    s.getRange('A1:B6').setValues([
      ['Задание №1', 'Интерактивный отчёт NovaSkill'],
      ['Ссылка на страницу', ''],
      ['Исходный код', ''],
      ['Краткий вывод', 'Да, переходить на собственный отдел стоит, но поэтапно. За два месяца поток вырос на 91 %, а медиана первого касания у подрядчика — 8 ч 40 мин, хотя рабочих часов ему хватает. Нужны 7 менеджеров в смене и 12 в штате (10 базово плюс резерв 20 %), со сдвигом графика на 18:30–22:30. Подрядчика стоит оставить на дни запусков, а до найма сравнить стоимость: в данных её нет.'],
      ['Фактическое время работы', ''],
      ['AI-инструменты', 'Claude Opus 5.6'],
    ]);
    s.setColumnWidth(1, 220).setColumnWidth(2, 640);
    s.getRange('A1:B6').setWrap(true).setVerticalAlignment('top');
    s.getRange('A1:A6').setFontWeight('bold');
    s.getRange('B1').setFontWeight('bold');
  }
  emailSheet_(ss);
  SpreadsheetApp.getUi().alert('Листы «' + SHEET_1 + '» и «' + SHEET_2 + '» готовы.');
}

function connectBot() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();
  props.setProperty('SHEET_ID', SpreadsheetApp.getActiveSpreadsheet().getId());

  const t = ui.prompt('Токен бота', 'Вставьте токен от @BotFather:', ui.ButtonSet.OK_CANCEL);
  if (t.getSelectedButton() !== ui.Button.OK) return;
  const token = t.getResponseText().trim();
  if (!/^\d+:[\w-]{30,}$/.test(token)) return ui.alert('Это не похоже на токен. Он выглядит так: 123456789:AA…');

  const u = ui.prompt('Адрес веб-приложения', 'Вставьте URL из окна «Начать развертывание», он заканчивается на /exec:', ui.ButtonSet.OK_CANCEL);
  if (u.getSelectedButton() !== ui.Button.OK) return;
  const url = u.getResponseText().trim();
  if (!/^https:\/\/script\.google\.com\/.+\/exec$/.test(url)) return ui.alert('Адрес должен начинаться с https://script.google.com/ и заканчиваться на /exec.');

  props.setProperty('TOKEN', token);
  const key = Utilities.getUuid();
  props.setProperty('KEY', key); // отсекает чужие запросы на адрес веб-приложения
  stopPolling_();
  const r = api_('setWebhook', { url: url + '?key=' + key, allowed_updates: ['message'], max_connections: 5 });
  if (!r.ok) return ui.alert('Telegram ответил ошибкой: ' + r.description);
  ui.alert('Бот @' + api_('getMe').result.username + ' подключён. Отправьте ему любой email.');
}

function checkBot() {
  const ui = SpreadsheetApp.getUi();
  if (!PropertiesService.getScriptProperties().getProperty('TOKEN')) return ui.alert('Сначала выполните пункт 2.');
  const me = api_('getMe');
  if (!me.ok) return ui.alert('Токен не подходит: ' + me.description);
  const w = api_('getWebhookInfo').result;
  ui.alert('Бот: @' + me.result.username +
    '\nРежим: ' + (w.url ? 'мгновенный' : 'опрос раз в минуту') +
    '\nВ очереди: ' + w.pending_update_count +
    '\nПоследняя ошибка: ' + (w.last_error_message
      ? w.last_error_message + ' (' + time_(new Date(w.last_error_date * 1000)) + ')' : 'нет'));
}

/** Если Telegram не может достучаться до веб-приложения, скрипт сам забирает сообщения. */
function enablePolling() {
  const ui = SpreadsheetApp.getUi();
  if (!PropertiesService.getScriptProperties().getProperty('TOKEN')) return ui.alert('Сначала выполните пункт 2.');
  const r = api_('deleteWebhook');
  if (!r.ok) return ui.alert('Telegram ответил ошибкой: ' + r.description);
  stopPolling_();
  ScriptApp.newTrigger('poll').timeBased().everyMinutes(1).create();
  ui.alert('Запасной режим включён. Бот отвечает в течение минуты.');
}

function stopPolling_() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'poll')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

/* ---------- Работа бота ---------- */

function doPost(e) {
  const key = PropertiesService.getScriptProperties().getProperty('KEY');
  if (key && e && e.parameter.key === key && e.postData) {
    try { handle_(JSON.parse(e.postData.contents)); } catch (err) { console.error(err); }
  }
  // Именно HtmlService: ContentService отвечает редиректом 302, и Telegram шлёт сообщение повторно
  return HtmlService.createHtmlOutput('ok');
}

function poll() {
  const props = PropertiesService.getScriptProperties();
  const r = api_('getUpdates', { offset: Number(props.getProperty('OFFSET') || 0), allowed_updates: ['message'] });
  if (!r.ok) return console.error(r.description);
  r.result.forEach(u => {
    handle_(u);
    props.setProperty('OFFSET', String(u.update_id + 1));
  });
}

function handle_(update) {
  const msg = update.message;
  if (!msg) return;
  const emails = (msg.text || msg.caption || '').match(EMAIL_RE) || [];
  let reply;

  if (!emails.length) {
    reply = (msg.text || '').startsWith('/start')
      ? 'Пришлите email, и я запишу его в таблицу.'
      : 'Не нашёл email в сообщении. Пример: name@example.com';
  } else {
    const lock = LockService.getScriptLock();
    try {
      lock.waitLock(20000);
      const cache = CacheService.getScriptCache();
      const id = 'u' + update.update_id;
      if (cache.get(id)) return; // Telegram прислал то же сообщение повторно
      save_(emails);
      cache.put(id, '1', 21600);
      reply = 'Записал: ' + emails.join(', ');
    } catch (err) {
      console.error(err);
      reply = 'Не удалось записать в таблицу. Отправьте email ещё раз.';
    } finally {
      lock.releaseLock();
    }
  }
  api_('sendMessage', { chat_id: msg.chat.id, text: reply });
}

function save_(emails) {
  const ss = SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SHEET_ID'));
  const sheet = emailSheet_(ss);
  const now = time_(new Date());
  sheet.getRange(sheet.getLastRow() + 1, 1, emails.length, 2)
    .setNumberFormat('@')
    .setValues(emails.map(x => [x, now]));
  SpreadsheetApp.flush();
}

function emailSheet_(ss) {
  let s = ss.getSheetByName(SHEET_2);
  if (!s) {
    s = ss.insertSheet(SHEET_2, ss.getNumSheets());
    s.getRange('A1:B1').setValues([['Email', 'Получен (МСК)']]).setFontWeight('bold');
    s.setFrozenRows(1);
    s.setColumnWidth(1, 320).setColumnWidth(2, 180);
  }
  return s;
}

function time_(d) { return Utilities.formatDate(d, TIMEZONE, 'dd.MM.yyyy HH:mm:ss'); }

function api_(method, payload) {
  const token = PropertiesService.getScriptProperties().getProperty('TOKEN');
  const r = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/' + method, {
    method: 'post', contentType: 'application/json',
    payload: JSON.stringify(payload || {}), muteHttpExceptions: true,
  });
  return JSON.parse(r.getContentText());
}
