/**
 * КАССА — API для Telegram Mini App поверх Google Таблицы.
 *
 * Листы, которые создаёт setup():
 *   «Операции»  — одна строка = одна операция (депозит / ретен)
 *   «Клиенты»   — справочник клиентов со статусом и менеджером
 *   «Менеджеры» — список менеджеров (галочка «Активен»)
 * Старый «Лист4» не трогается — из него только переносятся данные.
 *
 * Свойства скрипта (Настройки проекта → Свойства скрипта):
 *   BOT_TOKEN   — токен бота от @BotFather (обязательно)
 *   ALLOWED_IDS — Telegram ID владельцев через запятую: у них всегда полный доступ
 *
 * Остальные пользователи — на листе «Доступ». Новый человек, открывший приложение,
 * попадает туда со статусом «Ожидает», админ одобряет его прямо в приложении.
 */

const SH = { OPS: 'Операции', CLIENTS: 'Клиенты', MANAGERS: 'Менеджеры', USERS: 'Доступ' };
const OPS_HEAD = ['ID', 'Дата', 'ID клиента', 'Клиент', 'Менеджер', 'Операция', 'Сумма USDT', 'Комментарий', 'Кто внёс', 'Создано'];
const CL_HEAD = ['ID', 'Имя', 'Менеджер', 'Статус', 'Заметка', 'Добавлен'];
const MG_HEAD = ['Менеджер', 'Активен'];
const US_HEAD = ['Telegram ID', 'Имя', 'Username', 'Роль', 'Статус', 'Добавлен'];
const ROLES = ['Сотрудник', 'Админ'];
const APP_URL = 'https://effdjonik-star.github.io/kassa/';
const TYPES = ['Депозит', 'Ретен'];
const STATUSES = ['В работе', 'На пополнении', 'Срез', 'Пусто'];
const OLD_SHEET = 'Лист4';
const SHEET_ID = '1UGe2opWr9JDIX7pxqGowrvXrDME6vAbWTTZdOdWs7BE'; // таблица «Касса (база для бота)»
function ss_() { return SpreadsheetApp.openById(SHEET_ID); }

/* ───────────── Первичная настройка (запустить 1 раз из редактора) ───────────── */

function setup() {
  const ss = ss_();
  const ops = ensureSheet_(ss, SH.OPS, OPS_HEAD);
  const cl = ensureSheet_(ss, SH.CLIENTS, CL_HEAD);
  const mg = ensureSheet_(ss, SH.MANAGERS, MG_HEAD);
  const us = ensureSheet_(ss, SH.USERS, US_HEAD);
  us.getRange('A:A').setNumberFormat('@');
  us.getRange('F:F').setNumberFormat('dd.mm.yyyy hh:mm');
  const now = new Date();

  const old = ss.getSheetByName(OLD_SHEET);
  if (old) {
    const last = old.getLastRow();
    // Клиенты из I2:M
    if (cl.getLastRow() < 2 && last >= 2) {
      const clRows = old.getRange('I2:M' + last).getValues()
        .filter(r => r[0] !== '' && String(r[1]).trim() !== '')
        .map(r => [Number(r[0]), String(r[1]).trim(), String(r[2]).trim(),
                   STATUSES.indexOf(r[3]) >= 0 ? r[3] : 'Пусто', String(r[4] || '').trim(), now]);
      if (clRows.length) cl.getRange(2, 1, clRows.length, CL_HEAD.length).setValues(clRows);

      const managers = [...new Set(clRows.map(r => r[2]).filter(Boolean))];
      if (managers.length && mg.getLastRow() < 2) {
        mg.getRange(2, 1, managers.length, 2).setValues(managers.map(m => [m, true]));
      }
    }
    // Операции из A6:G — переносим только заполненные (есть клиент и сумма)
    if (ops.getLastRow() < 2 && last >= 6) {
      const byId = {};
      rows_(SH.CLIENTS).forEach(r => byId[Number(r[0])] = r);
      const opRows = old.getRange('A6:G' + last).getValues()
        .filter(r => r[0] instanceof Date && r[1] !== '' && typeof r[5] === 'number' && r[5] > 0 && TYPES.indexOf(r[3]) >= 0)
        .map((r, i) => {
          const c = byId[Number(r[1])] || [];
          return [i + 1, r[0], Number(r[1]), c[1] || '', c[2] || '', r[3], r[5], String(r[6] || ''), 'перенос из Лист4', now];
        });
      if (opRows.length) ops.getRange(2, 1, opRows.length, OPS_HEAD.length).setValues(opRows);
    }
  }

  // Форматы и выпадающие списки
  ops.getRange('A:A').setNumberFormat('0');
  ops.getRange('B:B').setNumberFormat('dd.mm.yyyy');
  ops.getRange('G:G').setNumberFormat('#,##0.00');
  ops.getRange('J:J').setNumberFormat('dd.mm.yyyy hh:mm');
  cl.getRange('F:F').setNumberFormat('dd.mm.yyyy');
  ops.getRange('F2:F').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(TYPES, true).build());
  cl.getRange('D2:D').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).build());
  const mgCount = mg.getRange('A2:A').getValues().filter(r => r[0] !== '').length;
  mg.getRange('B2:B').clearDataValidations().clearContent();
  if (mgCount) mg.getRange(2, 2, mgCount, 1).insertCheckboxes().setValue(true);

  Logger.log('Готово: клиентов %s, операций %s, менеджеров %s',
    Math.max(cl.getLastRow() - 1, 0), Math.max(ops.getLastRow() - 1, 0), mgCount);
}

function ensureSheet_(ss, name, head) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, head.length).setValues([head])
      .setFontWeight('bold').setBackground('#111111').setFontColor('#c8ff1a');
    sh.setFrozenRows(1);
  }
  return sh;
}

/* ───────────── Веб-API ───────────── */

function doGet() {
  return ContentService.createTextOutput('КАССА API работает');
}

function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const user = auth_(req.initData);
    const acc = access_(user);
    const who = [user.first_name, user.last_name].filter(Boolean).join(' ') || ('id' + user.id);
    const p = req.payload || {};
    const needAdmin = () => { if (!acc.admin) throw new Error('Это может делать только админ'); };
    switch (req.action) {
      case 'load': break;
      case 'addOp':        withLock_(() => addOp_(p, who)); break;
      case 'deleteOp':     withLock_(() => deleteOp_(p)); break;
      case 'addClient':    withLock_(() => addClient_(p)); break;
      case 'updateClient': withLock_(() => updateClient_(p)); break;
      case 'setUser':      needAdmin(); withLock_(() => setUser_(p, user)); break;
      case 'addUser':      needAdmin(); withLock_(() => addUser_(p)); break;
      case 'removeUser':   needAdmin(); withLock_(() => removeUser_(p, user)); break;
      default: throw new Error('Неизвестное действие');
    }
    out = { ok: true, data: load_(acc, user) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ───────────── Проверка, что запрос пришёл из Telegram ───────────── */

function auth_(initData) {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty('BOT_TOKEN');
  if (!token) throw new Error('В скрипте не задан BOT_TOKEN');
  if (!initData) throw new Error('Откройте приложение из Telegram');

  const params = {};
  String(initData).split('&').forEach(pair => {
    const i = pair.indexOf('=');
    if (i > 0) params[dec_(pair.slice(0, i))] = dec_(pair.slice(i + 1));
  });
  const hash = params.hash;
  delete params.hash;
  const dcs = Object.keys(params).sort().map(k => k + '=' + params[k]).join('\n');
  const secret = Utilities.computeHmacSha256Signature(bytes_(token), bytes_('WebAppData'));
  const calc = hex_(Utilities.computeHmacSha256Signature(bytes_(dcs), secret));
  if (calc !== hash) throw new Error('Подпись Telegram не прошла проверку');
  if (Date.now() / 1000 - Number(params.auth_date) > 86400) throw new Error('Сессия устарела — закройте и откройте приложение заново');

  return JSON.parse(params.user || '{}');
}

/* ───────────── Доступ ───────────── */

function fullName_(u) { return [u.first_name, u.last_name].filter(Boolean).join(' ') || ('id' + u.id); }
function isOwner_(id) { return idList_('ALLOWED_IDS').indexOf(String(id)) >= 0; }

// Кто это и что ему можно. Незнакомца записывает в заявки и бросает NO_ACCESS.
function access_(user) {
  const id = String(user.id);
  if (isOwner_(id)) return { role: 'Владелец', admin: true };
  const r = rows_(SH.USERS).find(x => String(x[0]) === id);
  if (r && r[4] === 'Активен') return { role: String(r[3] || 'Сотрудник'), admin: r[3] === 'Админ' };
  if (r && r[4] === 'Отклонён') throw new Error('NO_ACCESS_DENIED:' + id);
  if (!r) {
    withLock_(() => {
      if (rows_(SH.USERS).some(x => String(x[0]) === id)) return;
      const uname = user.username ? '@' + user.username : '';
      sheet_(SH.USERS).appendRow([id, fullName_(user), uname, 'Сотрудник', 'Ожидает', new Date()]);
      notifyAdmins_('🔔 Заявка на доступ к Кассе\n' + fullName_(user) + (uname ? ' ' + uname : '') + '\nID: ' + id +
        '\n\nОткройте Кассу → «Доступ», чтобы одобрить.');
    });
  }
  throw new Error('NO_ACCESS:' + id);
}

function findUserRow_(id) {
  const idx = rows_(SH.USERS).findIndex(x => String(x[0]) === String(id));
  return idx < 0 ? 0 : idx + 2;
}

function setUser_(p, me) {
  if (isOwner_(p.id)) throw new Error('Владельца изменить нельзя');
  const row = findUserRow_(p.id);
  if (!row) throw new Error('Пользователь не найден');
  const sh = sheet_(SH.USERS);
  if (p.role !== undefined) {
    if (ROLES.indexOf(p.role) < 0) throw new Error('Неверная роль');
    sh.getRange(row, 4).setValue(p.role);
  }
  if (p.status !== undefined) {
    if (['Активен', 'Отклонён', 'Ожидает'].indexOf(p.status) < 0) throw new Error('Неверный статус');
    if (String(p.id) === String(me.id) && p.status !== 'Активен') throw new Error('Нельзя закрыть доступ самому себе');
    const was = sh.getRange(row, 5).getValue();
    sh.getRange(row, 5).setValue(p.status);
    if (p.status === 'Активен' && was !== 'Активен') {
      sendTg_(p.id, '✅ Вам открыт доступ к Кассе', true);
    }
  }
}

function addUser_(p) {
  const id = String(p.id || '').trim();
  if (!/^\d{5,15}$/.test(id)) throw new Error('Telegram ID — это только цифры');
  if (isOwner_(id)) throw new Error('Это владелец, у него уже есть доступ');
  const role = ROLES.indexOf(p.role) >= 0 ? p.role : 'Сотрудник';
  const row = findUserRow_(id);
  const sh = sheet_(SH.USERS);
  if (row) {
    sh.getRange(row, 4, 1, 2).setValues([[role, 'Активен']]);
    if (p.name) sh.getRange(row, 2).setValue(String(p.name).trim());
  } else {
    sh.appendRow([id, String(p.name || '').trim() || ('id' + id), '', role, 'Активен', new Date()]);
  }
  sendTg_(id, '✅ Вам открыт доступ к Кассе', true);
}

function removeUser_(p, me) {
  if (String(p.id) === String(me.id)) throw new Error('Нельзя удалить самого себя');
  if (isOwner_(p.id)) throw new Error('Владельца удалить нельзя');
  const row = findUserRow_(p.id);
  if (row) sheet_(SH.USERS).deleteRow(row);
}

/* ───────────── Сообщения в Telegram ───────────── */

function sendTg_(chatId, text, withButton) {
  try {
    const token = PropertiesService.getScriptProperties().getProperty('BOT_TOKEN');
    const body = { chat_id: chatId, text: text };
    if (withButton) body.reply_markup = { inline_keyboard: [[{ text: '💸 Открыть Кассу', web_app: { url: APP_URL } }]] };
    UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendMessage',
      { method: 'post', contentType: 'application/json', payload: JSON.stringify(body), muteHttpExceptions: true });
  } catch (e) { console.warn('sendTg_: ' + e); }
}

function notifyAdmins_(text) {
  const ids = idList_('ALLOWED_IDS').concat(
    rows_(SH.USERS).filter(r => r[4] === 'Активен' && r[3] === 'Админ').map(r => String(r[0])));
  [...new Set(ids)].forEach(id => sendTg_(id, text, true));
}

// Запустить 1 раз из редактора: даёт скрипту право писать в Telegram и проверяет уведомления
function testNotify() {
  ensureSheet_(ss_(), SH.USERS, US_HEAD).getRange('A:A').setNumberFormat('@');
  notifyAdmins_('✅ Уведомления Кассы работают. Сюда будут приходить заявки на доступ.');
}
function idList_(key) {
  return (PropertiesService.getScriptProperties().getProperty(key) || '').split(',').map(s => s.trim()).filter(Boolean);
}
function dec_(s) { return decodeURIComponent(s.replace(/\+/g, ' ')); }
function bytes_(s) { return Utilities.newBlob(s).getBytes(); }
function hex_(b) { return b.map(x => ('0' + ((x + 256) % 256).toString(16)).slice(-2)).join(''); }

/* ───────────── Чтение ───────────── */

function load_(acc, me) {
  const tz = ss_().getSpreadsheetTimeZone();
  const clients = rows_(SH.CLIENTS).filter(r => r[0] !== '').map(r => ({
    id: Number(r[0]), name: String(r[1]), manager: String(r[2]),
    status: STATUSES.indexOf(r[3]) >= 0 ? r[3] : 'Пусто', note: String(r[4] || '')
  }));
  const managers = rows_(SH.MANAGERS).filter(r => r[0] !== '' && r[1] !== false).map(r => String(r[0]));
  const ops = rows_(SH.OPS).filter(r => r[0] !== '' && r[1] instanceof Date).map(r => ({
    id: Number(r[0]), date: Utilities.formatDate(r[1], tz, 'yyyy-MM-dd'),
    clientId: Number(r[2]), client: String(r[3]), manager: String(r[4]),
    type: String(r[5]), amount: Number(r[6]) || 0, comment: String(r[7] || ''), by: String(r[8] || '')
  }));
  const tzf = d => d instanceof Date ? Utilities.formatDate(d, tz, 'yyyy-MM-dd') : '';
  const users = acc && acc.admin ? rows_(SH.USERS).filter(r => r[0] !== '').map(r => ({
    id: String(r[0]), name: String(r[1]), username: String(r[2] || ''), role: String(r[3] || 'Сотрудник'),
    status: String(r[4] || 'Ожидает'), date: tzf(r[5])
  })) : [];
  const owners = acc && acc.admin ? idList_('ALLOWED_IDS') : [];
  return {
    clients: clients, managers: managers, ops: ops, types: TYPES, statuses: STATUSES, roles: ROLES,
    me: me ? { id: String(me.id), name: fullName_(me), role: acc.role, admin: acc.admin } : null,
    users: users, owners: owners, isAdmin: true
  };
}

function sheet_(name) { return ss_().getSheetByName(name); }
function rows_(name) {
  const sh = sheet_(name);
  const n = sh.getLastRow();
  return n < 2 ? [] : sh.getRange(2, 1, n - 1, sh.getLastColumn()).getValues();
}
function nextId_(name) {
  return rows_(name).reduce((m, r) => Math.max(m, Number(r[0]) || 0), 0) + 1;
}
function findRow_(name, id) {
  const idx = rows_(name).findIndex(r => Number(r[0]) === Number(id));
  if (idx < 0) throw new Error('Запись не найдена');
  return idx + 2;
}
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ───────────── Запись ───────────── */

function addOp_(p, who) {
  const amount = Number(String(p.amount).replace(',', '.'));
  if (!(amount > 0)) throw new Error('Сумма должна быть больше нуля');
  if (TYPES.indexOf(p.type) < 0) throw new Error('Неверный тип операции');
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(p.date || '');
  if (!m) throw new Error('Неверная дата');
  const c = rows_(SH.CLIENTS).find(r => Number(r[0]) === Number(p.clientId));
  if (!c) throw new Error('Клиент не найден');
  sheet_(SH.OPS).appendRow([
    nextId_(SH.OPS), new Date(+m[1], +m[2] - 1, +m[3]), Number(c[0]), c[1], c[2],
    p.type, amount, String(p.comment || '').slice(0, 500), who, new Date()
  ]);
}

function deleteOp_(p) {
  sheet_(SH.OPS).deleteRow(findRow_(SH.OPS, p.id));
}

function addClient_(p) {
  const name = String(p.name || '').trim();
  const manager = String(p.manager || '').trim();
  if (!name) throw new Error('Укажите имя клиента');
  if (!manager) throw new Error('Укажите менеджера');
  const status = STATUSES.indexOf(p.status) >= 0 ? p.status : 'В работе';
  sheet_(SH.CLIENTS).appendRow([nextId_(SH.CLIENTS), name, manager, status, String(p.note || ''), new Date()]);
  ensureManager_(manager);
}

function updateClient_(p) {
  const row = findRow_(SH.CLIENTS, p.id);
  const sh = sheet_(SH.CLIENTS);
  if (p.status !== undefined) {
    if (STATUSES.indexOf(p.status) < 0) throw new Error('Неверный статус');
    sh.getRange(row, 4).setValue(p.status);
  }
  if (p.manager !== undefined && String(p.manager).trim()) {
    sh.getRange(row, 3).setValue(String(p.manager).trim());
    ensureManager_(String(p.manager).trim());
  }
  if (p.note !== undefined) sh.getRange(row, 5).setValue(String(p.note).slice(0, 500));
  if (p.name !== undefined && String(p.name).trim()) sh.getRange(row, 2).setValue(String(p.name).trim());
}

function ensureManager_(name) {
  const exists = rows_(SH.MANAGERS).some(r => String(r[0]).trim() === name);
  if (!exists) {
    const sh = sheet_(SH.MANAGERS);
    sh.appendRow([name, true]);
    sh.getRange(sh.getLastRow(), 2).insertCheckboxes().setValue(true);
  }
}
