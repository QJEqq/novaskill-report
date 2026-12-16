/**
 * Telegram-бот: каждый присланный email попадает на лист «Задача 2».
 * Работает внутри самой Google Таблицы (Расширения → Apps Script), отдельный сервер не нужен.
 *
 * Токен в код НЕ писать. Настройки проекта → Свойства скрипта:
 *   BOT_TOKEN   токен от @BotFather
 *   WEBAPP_URL  адрес веб-приложения после развёртывания (заканчивается на /exec)
 * Потом один раз запустить функцию setup.
 */

const SHEET_NAME = 'Задача 2';
// Первый символ только буква или цифра: так в ячейку не попадёт формула вроде «=...» или «+...».
const EMAIL = /[a-z0-9][a-z0-9._%+-]*@(?:[a-z0-9](?:[a-z0-9-]*[a-z0-9])?\.)+[a-z]{2,}/gi;

function setup() {
  const props = PropertiesService.getScriptProperties();
  const url = props.getProperty('WEBAPP_URL');
  if (!props.getProperty('BOT_TOKEN') || !url) throw new Error('Заполни BOT_TOKEN и WEBAPP_URL в свойствах скрипта');
  if (!/\/exec$/.test(url)) throw new Error('WEBAPP_URL должен кончаться на /exec: адрес /dev открывается только владельцу');

  // Секрет в адресе: без него чужой запрос не сможет писать в таблицу.
  const key = props.getProperty('SECRET') || Utilities.getUuid();
  const book = SpreadsheetApp.getActiveSpreadsheet();
  props.setProperties({ SECRET: key, BOOK_ID: book.getId() });
  getSheet_(book);

  telegram_('setWebhook', { url: url + '?key=' + key, allowed_updates: ['message'], drop_pending_updates: true });
  console.log('Готово: бот подключён к таблице');
}

function doPost(e) {
  try {
    const props = PropertiesService.getScriptProperties();
    const secret = props.getProperty('SECRET');
    if (!secret || e.parameter.key !== secret) return ok_();
    handle_(JSON.parse(e.postData.contents), props);
  } catch (err) {
    console.error(err && err.message);
  }
  return ok_();
}

function handle_(update, props) {
  const message = update.message;
  if (!message) return;

  // Telegram может прислать одно сообщение повторно, второй раз его не записываем.
  const cache = CacheService.getScriptCache();
  const id = 'u' + update.update_id;
  if (cache.get(id)) return;

  const emails = (message.text || message.caption || '').match(EMAIL) || [];
  let answer = 'Пришли email, например name@example.com, и я добавлю его в таблицу.';

  if (emails.length) {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000); // два сообщения сразу не затрут друг друга
    try {
      const sheet = getSheet_(SpreadsheetApp.openById(props.getProperty('BOOK_ID')));
      const time = Utilities.formatDate(new Date(), 'Europe/Moscow', 'dd.MM.yyyy HH:mm:ss');
      const rows = emails.map(email => [time, email]);
      sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, 2).setNumberFormat('@').setValues(rows);
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
    answer = 'Записано в таблицу: ' + emails.join(', ');
  }

  cache.put(id, '1', 21600);
  telegram_('sendMessage', { chat_id: message.chat.id, text: answer });
}

function getSheet_(book) {
  let sheet = book.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = book.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, 2).setValues([['Когда (МСК)', 'Email']]).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function telegram_(method, payload) {
  const token = PropertiesService.getScriptProperties().getProperty('BOT_TOKEN');
  const response = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/' + method, {
    method: 'post', contentType: 'application/json', payload: JSON.stringify(payload), muteHttpExceptions: true
  });
  if (response.getResponseCode() !== 200) throw new Error(method + ': ' + response.getContentText());
}

// Именно HtmlService: ContentService отвечает перенаправлением 302, и Telegram считает это ошибкой.
function ok_() {
  return HtmlService.createHtmlOutput('ok');
}

/** Диагностика: запустить вручную, если бот молчит. Токен и секрет в журнал не попадают. */
function check() {
  const p = PropertiesService.getScriptProperties();
  const token = (p.getProperty('BOT_TOKEN') || '').trim();
  const url = (p.getProperty('WEBAPP_URL') || '').trim();
  console.log('Токен похож на настоящий: ' + /^\d+:[\w-]{30,}$/.test(token));
  console.log('Лишние пробелы в токене: ' + (token !== p.getProperty('BOT_TOKEN')));
  console.log('Адрес кончается на /exec: ' + /\/exec$/.test(url));
  console.log('setup сохранил секрет: ' + Boolean(p.getProperty('SECRET')));

  const r = JSON.parse(UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/getWebhookInfo', { muteHttpExceptions: true }).getContentText());
  if (!r.ok) { console.log('Telegram не принял токен: ' + r.description); return; }
  const w = r.result;
  console.log('Адрес привязан: ' + (w.url === url + '?key=' + p.getProperty('SECRET')) + (w.url ? '' : ' (пусто, setup не дошёл до конца)'));
  console.log('Ждут доставки: ' + w.pending_update_count);
  console.log('Последняя ошибка Telegram: ' + (w.last_error_message || 'нет'));
}
