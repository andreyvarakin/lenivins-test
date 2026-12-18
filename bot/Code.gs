/**
 * Задача 2: Telegram-бот, который записывает присланные email в Google Таблицу.
 *
 * Скрипт привязан к таблице (Расширения → Apps Script). Сервер не нужен.
 * Бот забирает сообщения опросом (getUpdates) по триггеру раз в минуту: вебхук на веб-приложение
 * Apps Script не работает, Telegram получает редирект 302 и застревает на первом сообщении.
 *
 * Настройка: см. README.md, раздел «Задача 2».
 *   1. Свойства скрипта: TELEGRAM_TOKEN = токен от @BotFather.
 *   2. Запустить setup() — создаст листы.
 *   3. Запустить startPolling() — снимет вебхук, если он был, и заберёт накопившиеся сообщения.
 *   4. Триггеры → добавить: функция poll, по времени, каждую минуту.
 */

const SHEET_TASK1 = 'Задание №1';
const SHEET_TASK2 = 'Задача 2';
const HEADER_TASK2 = ['Дата и время (МСК)', 'Email', 'Telegram', 'chat_id'];

// Заполняется в листе «Задание №1» при setup(); потом можно править прямо в таблице.
const TASK1_ROWS = [
  ['Пункт', 'Ответ'],
  ['Ссылка на страницу', 'ВСТАВИТЬ ССЫЛКУ НА СТРАНИЦУ'],
  ['Исходный код', 'ВСТАВИТЬ ССЫЛКУ НА КОД'],
  ['Вывод',
    'Переходить на собственный отдел стоит, но не ради числа людей: у подрядчика в смене 9,2 менеджера ' +
    'при расчётной потребности 7, а медиана первого ответа 8 ч 40 мин, и за 15 минут отвечают лишь 6% заявок. ' +
    '64% контактов приходят с 18:30 до 22:30, поэтому нужна своя команда со сменами под вечер и горячими ' +
    'заявками вне очереди: из 100 горячих полностью оплачивают 43, из 100 тёплых только 7. ' +
    'Штат: 7 человек в смене, 10 на графике 5/2, 12 с резервом. Переход за два месяца: сначала горячие заявки, ' +
    'потом тёплые; подрядчик остаётся резервом на дни запусков, где нужно 17–27 человек в смене.'],
  ['Время работы', 'ВСТАВИТЬ'],
  ['AI-инструменты', 'Claude Code (модель Claude Opus 5.5): страница-отчёт (HTML/CSS/JS без библиотек) и код бота. ' +
    'Бот: Telegram Bot API + Google Apps Script, данные пишутся в эту таблицу.'],
  ['Telegram-бот', '@iloyou_nova7k_bot — https://t.me/iloyou_nova7k_bot'],
];

const EMAIL_RE = /[A-Z0-9._%+-]+@[A-Z0-9-]+(?:\.[A-Z0-9-]+)*\.[A-Z]{2,}/gi;

function props_() { return PropertiesService.getScriptProperties(); }

function token_() {
  const t = props_().getProperty('TELEGRAM_TOKEN');
  if (!t) throw new Error('Нет свойства скрипта TELEGRAM_TOKEN (Настройки проекта → Свойства скрипта).');
  return t;
}

function spreadsheet_() {
  const id = props_().getProperty('SPREADSHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

/** Однократно: листы, заголовки, секрет вебхука. Повторный запуск ничего не ломает. */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Скрипт должен быть привязан к таблице: Расширения → Apps Script.');
  const p = props_();
  p.setProperty('SPREADSHEET_ID', ss.getId());
  if (!p.getProperty('WEBHOOK_SECRET')) p.setProperty('WEBHOOK_SECRET', Utilities.getUuid().replace(/-/g, ''));

  let s1 = ss.getSheetByName(SHEET_TASK1);
  if (!s1) {
    // переименовать первый пустой лист, если он есть
    const first = ss.getSheets()[0];
    s1 = (first && first.getLastRow() === 0 && !ss.getSheetByName(SHEET_TASK1)) ? first.setName(SHEET_TASK1) : ss.insertSheet(SHEET_TASK1);
  }
  if (s1.getLastRow() === 0) {
    s1.getRange(1, 1, TASK1_ROWS.length, 2).setValues(TASK1_ROWS);
    s1.getRange(1, 1, 1, 2).setFontWeight('bold');
    s1.setColumnWidth(1, 180); s1.setColumnWidth(2, 720);
    s1.getRange(1, 2, TASK1_ROWS.length, 1).setWrap(true);
    s1.setFrozenRows(1);
  }

  let s2 = ss.getSheetByName(SHEET_TASK2);
  if (!s2) s2 = ss.insertSheet(SHEET_TASK2);
  if (s2.getLastRow() === 0) {
    s2.getRange(1, 1, 1, HEADER_TASK2.length).setValues([HEADER_TASK2]).setFontWeight('bold');
    s2.setFrozenRows(1);
    s2.setColumnWidth(1, 160); s2.setColumnWidth(2, 260); s2.setColumnWidth(3, 160);
    s2.getRange('B:B').setNumberFormat('@'); // email как текст, без формул
  }
  Logger.log('Готово. Теперь: Развернуть → Новое развёртывание → Веб-приложение, затем setWebhook().');
}

/** Регистрирует вебхук в Telegram. Запускать после развёртывания веб-приложения. */
function setWebhook() {
  const p = props_();
  const base = p.getProperty('WEBAPP_URL') || ScriptApp.getService().getUrl();
  if (!base || !/\/exec$/.test(base)) {
    throw new Error('Не найден адрес веб-приложения (…/exec). Разверните веб-приложение или впишите его в свойство WEBAPP_URL.');
  }
  const secret = p.getProperty('WEBHOOK_SECRET');
  if (!secret) throw new Error('Сначала запустите setup().');
  const res = tg_('setWebhook', {
    url: base + '?s=' + secret,
    allowed_updates: ['message'],
    drop_pending_updates: true,
  });
  Logger.log(res);
}

/** Диагностика: что Telegram думает о вебхуке. */
function webhookInfo() { Logger.log(tg_('getWebhookInfo', {})); }

/**
 * Основной режим: опрос. Веб-приложение Apps Script отвечает на POST редиректом 302, Telegram считает
 * доставку вебхука неудачной и бесконечно повторяет первое обновление, остальные стоят в очереди
 * (проверено: pending_update_count растёт, last_error "302 Found"). Поэтому сообщения забираются
 * через getUpdates триггером «по времени, каждую минуту» (Триггеры → poll). Задержка ответа до минуты.
 */
function startPolling() {
  Logger.log(tg_('deleteWebhook', { drop_pending_updates: false }));
  poll();
}

function poll() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return; // предыдущий запуск ещё идёт
  try {
    const p = props_();
    const last = Number(p.getProperty('LAST_UPDATE_ID') || 0);
    const res = JSON.parse(tg_('getUpdates', { offset: last + 1, timeout: 0, allowed_updates: ['message'] }));
    if (!res.ok) throw new Error('getUpdates: ' + JSON.stringify(res));
    res.result.forEach(function (u) {
      // сначала запоминаем update_id: сообщение, на котором упали, не будет обрабатываться по кругу
      p.setProperty('LAST_UPDATE_ID', String(u.update_id));
      try {
        if (u.message && u.message.chat) handleMessage_(u.message);
      } catch (err) {
        console.error(err && err.stack || err);
      }
    });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput('ok');
}

function doPost(e) {
  try {
    const p = props_();
    if (!e || !e.parameter || e.parameter.s !== p.getProperty('WEBHOOK_SECRET')) {
      return ContentService.createTextOutput('forbidden');
    }
    const update = JSON.parse(e.postData.contents);
    const msg = update.message;
    if (!msg || !msg.chat) return ContentService.createTextOutput('ok');

    // Telegram может прислать одно обновление повторно (Apps Script отвечает ему редиректом 302,
    // и Telegram считает доставку неудачной). Обрабатываем каждый update_id один раз.
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const last = Number(p.getProperty('LAST_UPDATE_ID') || 0);
      if (update.update_id <= last) return ContentService.createTextOutput('dup');
      p.setProperty('LAST_UPDATE_ID', String(update.update_id));
    } finally {
      lock.releaseLock();
    }

    handleMessage_(msg);
  } catch (err) {
    console.error(err && err.stack || err);
  }
  return ContentService.createTextOutput('ok');
}

function handleMessage_(msg) {
  const chatId = msg.chat.id;
  const text = String(msg.text || msg.caption || '');

  if (/^\/start\b/.test(text)) {
    reply_(chatId, 'Привет! Пришлите email, и я запишу его в таблицу на лист «' + SHEET_TASK2 + '».');
    return;
  }

  const found = text.match(EMAIL_RE) || [];
  const emails = [];
  found.forEach(function (x) {
    const v = x.toLowerCase();
    if (emails.indexOf(v) < 0) emails.push(v);
  });

  if (!emails.length) {
    reply_(chatId, 'Не вижу email в сообщении. Пришлите адрес вида name@example.com.');
    return;
  }

  const sheet = spreadsheet_().getSheetByName(SHEET_TASK2);
  if (!sheet) throw new Error('Нет листа ' + SHEET_TASK2 + ': запустите setup().');
  const when = Utilities.formatDate(new Date(), 'Europe/Moscow', 'yyyy-MM-dd HH:mm:ss');
  const who = msg.from && msg.from.username ? '@' + msg.from.username : (msg.from && msg.from.first_name || '');
  const rows = emails.map(function (m) { return [when, m, who, String(chatId)]; });

  const lock = LockService.getScriptLock();
  const own = !lock.hasLock(); // из poll() блокировка уже взята
  if (own) lock.waitLock(20000);
  try {
    const start = sheet.getLastRow() + 1;
    sheet.getRange(start, 1, rows.length, rows[0].length).setValues(rows);
  } finally {
    if (own) lock.releaseLock();
  }

  reply_(chatId, (emails.length === 1 ? 'Записал в таблицу: ' : 'Записал в таблицу (' + emails.length + '): ') + emails.join(', '));
}

function reply_(chatId, text) {
  tg_('sendMessage', { chat_id: chatId, text: text, disable_web_page_preview: true });
}

function tg_(method, payload) {
  const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token_() + '/' + method, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });
  return res.getContentText();
}
