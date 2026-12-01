/**
 * Кадровый учёт из Telegram-чатов.
 *
 * Бот читает личные чаты владельца (через Telegram Business — нужен Telegram Premium) и рабочие
 * группы, куда его добавили. Раз в четыре часа разбирает новые сообщения через Claude и записывает
 * в эту таблицу отгулы, отпуска, больничные, повышения, найм, увольнения и поручения юристу.
 * Каждое утро присылает владельцу сводку. Сам бот никому, кроме владельца, не пишет.
 *
 * Всё живёт в этой таблице и в Google-аккаунте её владельца: сервер не нужен.
 * Настройка — меню «Бот → Подключить» в таблице.
 */

const MODEL = 'anthropic/claude-sonnet-5.5'; // модель Claude через OpenRouter: для разбора переписки достаточно Sonnet
const MODEL_FALLBACK = 'anthropic/claude-opus-5.5'; // запасная, если основная недоступна
const POLL_MINUTES = 5;        // как часто забирать сообщения из Telegram
const PROCESS_EVERY_HOURS = 4; // как часто разбирать их через Claude (1, 2, 4, 6, 8 или 12)
const DIGEST_HOUR = 9;         // утренняя сводка, час по часовому поясу проекта
const CONTEXT_MESSAGES = 20;   // сколько прошлых сообщений чата показывать для контекста
const BATCH_MESSAGES = 80;     // сколько новых сообщений одного чата за один запрос

const SHEET_EVENTS = 'События';
const SHEET_CHATS = 'Чаты';
const SHEET_MESSAGES = 'Сообщения';
const SHEET_PEOPLE = 'Люди';

const EVENTS_HEADER = ['Дата сообщения', 'Компания', 'Тип', 'Сотрудник', 'Суть', 'Даты / сроки',
  'Кто согласовал / поручил', 'Статус', 'Цитата', 'Ссылка', 'Чат', 'Записано'];
const CHATS_HEADER = ['ID чата', 'Название в Telegram', 'Компания', 'Добавлен', 'Читать'];
const READ = { YES: 'Да', NO: 'Нет', ASK: 'Спросить' };
const MESSAGES_HEADER = ['update_id', 'Дата', 'ID чата', 'Чат', 'ID сообщения', 'Автор',
  'Текст', 'Ответ на', 'Переслано от', 'Разобрано', 'ID автора'];
const PEOPLE_HEADER = ['Telegram ID', 'Ник', 'Имя в Telegram', 'ФИО', 'Должность', 'Компания', 'Комментарий', 'Добавлен'];
const PEOPLE_IN_PROMPT = 400; // сколько записей справочника показывать Claude

const TYPES = ['Отгул', 'Отпуск', 'Больничный', 'Повышение / изменение условий', 'Найм',
  'Увольнение', 'Поручение юристу', 'Другое кадровое'];
const STATUSES = ['Запрошено', 'Согласовано', 'Отклонено', 'Поручено', 'Выполнено', 'Неясно'];
const OWNER_CHAT_TITLE = 'Пересланное владельцем';

// ---------- меню и настройка ----------

function onOpen() {
  try { if (PropertiesService.getScriptProperties().getProperty('TELEGRAM_TOKEN')) ensureSheets_(); } catch (e) { /* не мешаем открыть таблицу */ }
  SpreadsheetApp.getUi().createMenu('Бот')
    .addItem('Подключить', 'setup')
    .addItem('Разобрать новые сообщения сейчас', 'processNow')
    .addItem('Прислать сводку сейчас', 'digest')
    .addSeparator()
    .addItem('Проверить состояние', 'status')
    .addItem('Как подключить личные чаты', 'businessHelp')
    .addItem('Спрашивать о новых собеседниках: вкл / выкл', 'toggleAskNew')
    .addToUi();
}

function setup() {
  const ui = SpreadsheetApp.getUi();
  const props = PropertiesService.getScriptProperties();

  const tg = ui.prompt('Подключение — шаг 1 из 2',
    'Вставьте токен бота от @BotFather (вида 123456:ABC…).', ui.ButtonSet.OK_CANCEL);
  if (tg.getSelectedButton() !== ui.Button.OK) return;
  const token = tg.getResponseText().trim();
  const me = tgCall_('getMe', {}, token);
  if (!me.ok) { ui.alert('Telegram не принял токен: ' + (me.description || 'неизвестная ошибка')); return; }

  const ak = ui.prompt('Подключение — шаг 2 из 2',
    'Вставьте ключ OpenRouter (начинается с sk-or-).', ui.ButtonSet.OK_CANCEL);
  if (ak.getSelectedButton() !== ui.Button.OK) return;
  const apiKey = ak.getResponseText().trim();
  if (!/^sk-or-/.test(apiKey)) { ui.alert('Это не похоже на ключ OpenRouter: он начинается с sk-or-.'); return; }

  props.setProperties({ TELEGRAM_TOKEN: token, OPENROUTER_API_KEY: apiKey, BOT_USERNAME: me.result.username });
  tgCall_('deleteWebhook', { drop_pending_updates: false });
  ensureSheets_();

  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('poll').timeBased().everyMinutes(POLL_MINUTES).create();
  ScriptApp.newTrigger('process').timeBased().everyHours(PROCESS_EVERY_HOURS).create();
  ScriptApp.newTrigger('digest').timeBased().atHour(DIGEST_HOUR).everyDays(1).create();

  const owner = props.getProperty('OWNER_ID');
  ui.alert('Готово',
    'Бот @' + me.result.username + ' подключён.\n\n' +
    (owner ? 'Владелец уже назначен.' :
      'Теперь откройте в Telegram бота @' + me.result.username + ' и нажмите «Старт» — ' +
      'так бот узнает, кому присылать сводки. Сделайте это сразу: владельцем станет первый, кто нажмёт «Старт».') +
    '\n\nПотом подключите личные чаты: меню «Бот → Как подключить личные чаты».',
    ui.ButtonSet.OK);
}

function askNew_() { return PropertiesService.getScriptProperties().getProperty('ASK_NEW') !== 'no'; }

function toggleAskNew() {
  const props = PropertiesService.getScriptProperties();
  props.setProperty('ASK_NEW', askNew_() ? 'no' : 'yes');
  SpreadsheetApp.getUi().alert(askNew_()
    ? 'Включено: о каждом новом собеседнике бот спросит, записывать ли его.'
    : 'Выключено: все подключённые в Telegram Business личные чаты записываются сразу, без вопроса. ' +
      'Удобно, если в Telegram выбраны «Только выбранные чаты». Выключить человека — /kontakty или колонка «Читать».');
}

function businessHelp() {
  const bot = PropertiesService.getScriptProperties().getProperty('BOT_USERNAME') || 'ваш_бот';
  SpreadsheetApp.getUi().alert('Как подключить личные чаты',
    '1. В Telegram откройте @BotFather → /mybots → @' + bot + ' → Bot Settings → Business Mode → Turn on.\n\n' +
    '2. В своём Telegram: Настройки → Telegram Business → Чат-боты. Введите @' + bot + ' и добавьте.\n\n' +
    '3. Там же выберите, какие чаты бот читает: все личные чаты или только выбранные (например, рабочие контакты). ' +
    'Права отвечать, отмечать прочитанным и прочие — выключите: боту нужно только читать.\n\n' +
    'Бот пришлёт вам в Telegram «Личные чаты подключены». О каждом новом собеседнике бот спросит, записывать ли его. ' +
    'Передумать — команда /kontakty в чате с ботом или колонка «Читать» на листе «Чаты». ' +
    'Компанию человека укажите на листе «Чаты».\n\n' +
    'Секретные чаты бот не видит. Отключить можно в любой момент там же, в Telegram Business.',
    SpreadsheetApp.getUi().ButtonSet.OK);
}

function status() {
  const props = PropertiesService.getScriptProperties().getProperties();
  const ss = SpreadsheetApp.getActive();
  const msgs = ss.getSheetByName(SHEET_MESSAGES);
  const pending = msgs ? msgs.getDataRange().getValues().slice(1).filter(r => !r[9]).length : 0;
  SpreadsheetApp.getUi().alert(
    'Бот: ' + (props.BOT_USERNAME ? '@' + props.BOT_USERNAME : 'не подключён') + '\n' +
    'Владелец: ' + (props.OWNER_NAME || 'ещё не нажал «Старт»') + '\n' +
    'Личные чаты: ' + (props.BUSINESS_CONNECTION_ID ? 'подключены' : 'не подключены (меню «Как подключить личные чаты»)') + '\n' +
    'Вопрос о новых собеседниках: ' + (props.ASK_NEW === 'no' ? 'выключен — записываю всех подключённых' : 'включён') + '\n' +
    'Чатов: ' + Math.max(0, (ss.getSheetByName(SHEET_CHATS) || { getLastRow: () => 1 }).getLastRow() - 1) + '\n' +
    'Сообщений ждут разбора: ' + pending + '\n' +
    'Последняя ошибка: ' + (props.LAST_ERROR || 'нет'));
}

function ensureSheets_() {
  const ss = SpreadsheetApp.getActive();
  [[SHEET_EVENTS, EVENTS_HEADER], [SHEET_CHATS, CHATS_HEADER], [SHEET_MESSAGES, MESSAGES_HEADER], [SHEET_PEOPLE, PEOPLE_HEADER]]
    .forEach(([name, header]) => {
      let sh = ss.getSheetByName(name);
      if (!sh) sh = ss.insertSheet(name);
      if (sh.getLastRow() === 0) {
        sh.appendRow(header);
        sh.setFrozenRows(1);
        sh.getRange(1, 1, 1, header.length).setFontWeight('bold');
      }
    });
  const events = ss.getSheetByName(SHEET_EVENTS);
  const statusCol = EVENTS_HEADER.indexOf('Статус') + 1;
  events.getRange(2, statusCol, events.getMaxRows() - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).setAllowInvalid(true).build());
  const msgsSheet = ss.getSheetByName(SHEET_MESSAGES);
  if (msgsSheet.getRange(1, 11).getValue() !== 'ID автора') msgsSheet.getRange(1, 11).setValue('ID автора').setFontWeight('bold');
  const chatsSheet = ss.getSheetByName(SHEET_CHATS);
  if (chatsSheet.getRange(1, 5).getValue() !== 'Читать') {   // таблица от прежней версии: добавляем колонку
    chatsSheet.getRange(1, 5).setValue('Читать').setFontWeight('bold');
    const n = chatsSheet.getLastRow() - 1;
    if (n > 0) chatsSheet.getRange(2, 5, n, 1).setValue(READ.YES);
  }
  chatsSheet.getRange(2, 5, chatsSheet.getMaxRows() - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList([READ.YES, READ.NO, READ.ASK], true).build());
  const first = ss.getSheets()[0];
  if (first.getName() !== SHEET_EVENTS && first.getLastRow() === 0) ss.deleteSheet(first);
}

// ---------- Telegram ----------

function tgCall_(method, payload, tokenOverride) {
  const token = tokenOverride || PropertiesService.getScriptProperties().getProperty('TELEGRAM_TOKEN');
  const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/' + method, {
    method: 'post', contentType: 'application/json', payload: JSON.stringify(payload), muteHttpExceptions: true,
  });
  try { return JSON.parse(res.getContentText()); } catch (e) { return { ok: false, description: res.getContentText() }; }
}

function sendToOwner_(text) {
  const owner = PropertiesService.getScriptProperties().getProperty('OWNER_ID');
  if (!owner) return;
  splitText_(text, 3900).forEach(part => tgCall_('sendMessage', { chat_id: owner, text: part, disable_web_page_preview: true }));
}

function splitText_(text, limit) {
  const parts = [];
  let rest = String(text);
  while (rest.length > limit) {
    let cut = rest.lastIndexOf('\n', limit);
    if (cut < limit / 2) cut = limit;
    parts.push(rest.slice(0, cut));
    rest = rest.slice(cut).replace(/^\n/, '');
  }
  if (rest) parts.push(rest);
  return parts;
}

/** Ссылка на сообщение: работает для супергрупп и публичных чатов, у обычных групп ссылок нет. */
function messageLink_(chatId, username, messageId) {
  if (username) return 'https://t.me/' + username + '/' + messageId;
  const s = String(chatId);
  if (s.indexOf('-100') === 0) return 'https://t.me/c/' + s.slice(4) + '/' + messageId;
  return '';
}

function authorName_(u) {
  if (!u) return '';
  const name = [u.first_name, u.last_name].filter(Boolean).join(' ');
  return name + (u.username ? ' (@' + u.username + ')' : '');
}

function forwardedFrom_(m) {
  const o = m.forward_origin;
  if (o) {
    if (o.type === 'user') return authorName_(o.sender_user);
    if (o.type === 'hidden_user') return o.sender_user_name || 'скрытый пользователь';
    if (o.type === 'chat' || o.type === 'channel') return (o.sender_chat || o.chat || {}).title || 'чат';
  }
  if (m.forward_from) return authorName_(m.forward_from);
  if (m.forward_sender_name) return m.forward_sender_name;
  return '';
}

// ---------- сбор сообщений ----------

function poll() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return;
  try {
    const props = PropertiesService.getScriptProperties();
    if (!props.getProperty('TELEGRAM_TOKEN')) return;
    const offset = Number(props.getProperty('OFFSET') || 0);
    const res = tgCall_('getUpdates', { offset: offset, timeout: 0, limit: 100,
      allowed_updates: ['message', 'edited_message', 'my_chat_member',
        'business_connection', 'business_message', 'edited_business_message', 'callback_query'] });
    if (!res.ok) { props.setProperty('LAST_ERROR', new Date().toISOString() + ' Telegram: ' + res.description); return; }
    if (!res.result.length) return;

    const ss = SpreadsheetApp.getActive();
    const msgs = ss.getSheetByName(SHEET_MESSAGES);
    const chats = chatMap_();
    const people = peopleMap_();
    const newPeople = [];
    const remember = u => rememberPerson_(u, people, newPeople);
    const rows = [];
    let maxId = offset - 1;

    res.result.forEach(u => {
      maxId = Math.max(maxId, u.update_id);
      if (u.my_chat_member) { onMembership_(u.my_chat_member, chats); return; }
      if (u.business_connection) { onBusinessConnection_(u.business_connection); return; }
      if (u.callback_query) { onButton_(u.callback_query, chats); return; }
      const bm = u.business_message || u.edited_business_message;
      if (bm) { remember(bm.from); remember(bm.chat); onBusinessMessage_(u, bm, !!u.edited_business_message, chats, rows); return; }
      const m = u.message || u.edited_message;
      if (!m) return;
      if (m.chat.type === 'private') {
        if (m.forward_origin && m.forward_origin.sender_user) remember(m.forward_origin.sender_user);
        onPrivate_(u, m, rows); return;
      }
      remember(m.from);
      const text = m.text || m.caption || '';
      if (!text) return;
      if (!chats[m.chat.id]) addChat_(m.chat, chats);
      rows.push([u.update_id, new Date(m.date * 1000), String(m.chat.id), m.chat.title || '',
        m.message_id, authorName_(m.from || m.sender_chat && { first_name: m.sender_chat.title }),
        (u.edited_message ? '(изменено) ' : '') + text,
        m.reply_to_message ? m.reply_to_message.message_id : '', forwardedFrom_(m), '', m.from ? String(m.from.id) : '']);
      if (m.chat.username) chats[m.chat.id].username = m.chat.username;
    });

    // если в этой же пачке владелец нажал «Не записывать», сообщения этого чата не сохраняем
    const keep = rows.filter(r => !chats[r[2]] || chats[r[2]].read !== READ.NO);
    if (keep.length) msgs.getRange(msgs.getLastRow() + 1, 1, keep.length, keep[0].length).setValues(keep);
    if (newPeople.length) {
      const ps = ss.getSheetByName(SHEET_PEOPLE);
      ps.getRange(ps.getLastRow() + 1, 1, newPeople.length, newPeople[0].length).setValues(newPeople);
    }
    props.setProperty('OFFSET', String(maxId + 1));
  } finally {
    lock.releaseLock();
  }
}

function onPrivate_(u, m, rows) {
  const props = PropertiesService.getScriptProperties();
  const owner = props.getProperty('OWNER_ID');
  const text = m.text || m.caption || '';
  if (!owner && /^\/start/.test(text)) {
    props.setProperties({ OWNER_ID: String(m.from.id), OWNER_NAME: authorName_(m.from) });
    tgCall_('sendMessage', { chat_id: m.chat.id, text:
      'Готово, сводки буду присылать сюда каждое утро.\n\n' +
      'Подключите меня к личным чатам (в таблице: меню «Бот → Как подключить личные чаты») и добавьте в рабочие группы — ' +
      'я буду записывать отгулы, отпуска, больничные, повышения, найм, увольнения и поручения вам в таблицу.\n\n' +
      'Если что-то важное пришло из чата, который я не читаю, просто перешлите мне — запишу так же.\n' +
      '/svodka — прислать сводку сейчас.\n/kontakty — кого из личных чатов я записываю.' });
    return;
  }
  if (String(m.from.id) !== owner) {
    tgCall_('sendMessage', { chat_id: m.chat.id, text: 'Этот бот работает только для своего владельца.' });
    return;
  }
  if (/^\/svodka|^\/сводка/i.test(text)) { digest(); return; }
  if (/^\/kontakty|^\/контакты|^\/chats/i.test(text)) { sendContacts_(); return; }
  if (/^\/start/.test(text)) { tgCall_('sendMessage', { chat_id: m.chat.id, text:
    'Я на связи. /svodka — сводка сейчас. /kontakty — кого из личных чатов я записываю.' }); return; }
  if (!text) return;
  rows.push([u.update_id, new Date(m.date * 1000), 'owner', OWNER_CHAT_TITLE, m.message_id,
    forwardedFrom_(m) || authorName_(m.from), text, '', forwardedFrom_(m) ? 'переслано владельцем' : '', '',
    m.forward_origin && m.forward_origin.sender_user ? String(m.forward_origin.sender_user.id) : (forwardedFrom_(m) ? '' : String(m.from.id))]);
  tgCall_('sendMessage', { chat_id: m.chat.id, text: 'Принято, запишу до утренней сводки.', reply_to_message_id: m.message_id });
}

/** Владелец подключил или отключил бота в Telegram Business (личные чаты). */
function onBusinessConnection_(bc) {
  const props = PropertiesService.getScriptProperties();
  const owner = props.getProperty('OWNER_ID');
  if (!owner) {
    tgCall_('sendMessage', { chat_id: bc.user_chat_id, text:
      'Сначала нажмите «Старт» в чате со мной, потом подключите меня в Telegram Business ещё раз.' });
    return;
  }
  if (String(bc.user.id) !== owner) return; // чужой аккаунт: не читаем и не отвечаем
  if (bc.is_enabled) {
    props.setProperty('BUSINESS_CONNECTION_ID', bc.id);
    sendToOwner_('Личные чаты подключены. Буду записывать кадровые события из них в таблицу. ' +
      'Каждый новый собеседник появится на листе «Чаты» — укажите там его компанию.');
  } else {
    props.deleteProperty('BUSINESS_CONNECTION_ID');
    sendToOwner_('Личные чаты отключены. Сообщения из них больше не приходят; рабочие группы и пересылка работают.');
  }
}

/** Сообщение в личном чате владельца — входящее или её собственное. Бот туда ничего не пишет. */
function onBusinessMessage_(u, m, edited, chats, rows) {
  const props = PropertiesService.getScriptProperties();
  if (m.business_connection_id !== props.getProperty('BUSINESS_CONNECTION_ID')) return;
  const text = m.text || m.caption || '';
  if (!text) return;
  const id = String(m.chat.id);
  const title = 'Личный: ' + authorName_(m.chat);
  if (!chats[id]) {
    if (askNew_()) {
      addChat_({ id: id, title: title }, chats, READ.ASK);
      askAboutChat_(id, authorName_(m.chat), text);
    } else {
      addChat_({ id: id, title: title }, chats, READ.YES);
    }
  }
  if (chats[id].read === READ.NO) return; // владелец решил не записывать — сообщение даже не сохраняем
  rows.push([u.update_id, new Date(m.date * 1000), id, title, m.message_id, authorName_(m.from),
    (edited ? '(изменено) ' : '') + text,
    m.reply_to_message ? m.reply_to_message.message_id : '', forwardedFrom_(m), '', m.from ? String(m.from.id) : '']);
}

function isPersonalChat_(chatId) { return /^\d+$/.test(String(chatId)); }

function onMembership_(cm, chats) {
  const st = cm.new_chat_member && cm.new_chat_member.status;
  if (cm.chat.type === 'private') return;
  if (st === 'member' || st === 'administrator') {
    if (!chats[cm.chat.id]) addChat_(cm.chat, chats);
    sendToOwner_('Меня добавили в чат «' + (cm.chat.title || cm.chat.id) + '». ' +
      'Укажите его компанию на листе «Чаты» — иначе в записях будет название чата.');
  } else if (st === 'left' || st === 'kicked') {
    sendToOwner_('Меня убрали из чата «' + (cm.chat.title || cm.chat.id) + '». Новые сообщения оттуда больше не приходят.');
  }
}

// ---------- справочник людей ----------

/** Лист «Люди»: Telegram ID → ФИО, должность, компания. Бот добавляет новых сам, остальное заполняет владелец. */
function peopleMap_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_PEOPLE);
  const map = {};
  if (!sh) return map;
  sh.getDataRange().getValues().slice(1).forEach((r, i) => {
    // строки без Telegram ID владелец может добавить сам — например, сотрудников, которых нет в Telegram
    const key = r[0] !== '' ? String(r[0]) : (r[3] ? 'manual:' + i : '');
    if (key) map[key] = { nick: r[1], tgName: r[2], fio: r[3], position: r[4], company: r[5], note: r[6] };
  });
  return map;
}

function rememberPerson_(u, people, newPeople) {
  if (!u || u.is_bot || !u.id || u.type && u.type !== 'private') return;
  const id = String(u.id);
  if (people[id]) return;
  const tgName = [u.first_name, u.last_name].filter(Boolean).join(' ');
  people[id] = { nick: u.username || '', tgName: tgName, fio: '', position: '', company: '', note: '' };
  newPeople.push([id, u.username ? '@' + u.username : '', tgName, '', '', '', '', new Date()]);
}

/** Как показать человека Claude: ФИО, должность и компания из справочника, иначе имя из Telegram. */
function personLabel_(p, fallback) {
  if (!p || !p.fio) return fallback;
  return p.fio + ([p.position, p.company].filter(Boolean).length ? ' (' + [p.position, p.company].filter(Boolean).join(', ') + ')' : '');
}

function peopleDirectory_(people) {
  return Object.keys(people).map(id => people[id]).filter(p => p.fio).slice(0, PEOPLE_IN_PROMPT)
    .map(p => '- ' + p.fio + (p.position ? ', ' + p.position : '') + (p.company ? ', ' + p.company : '') +
      ' — в Telegram: ' + [p.tgName, p.nick ? (String(p.nick).charAt(0) === '@' ? p.nick : '@' + p.nick) : ''].filter(Boolean).join(' ') +
      (p.note ? '; ' + p.note : '')).join('\n');
}

function chatMap_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_CHATS);
  const map = {};
  sh.getDataRange().getValues().slice(1).forEach((r, i) => {
    if (r[0] !== '') map[r[0]] = { title: r[1], company: r[2], read: r[4] || READ.YES, row: i + 2 };
  });
  return map;
}

function addChat_(chat, chats, read) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_CHATS);
  sh.appendRow([String(chat.id), chat.title || '', '', new Date(), read || READ.YES]);
  chats[chat.id] = { title: chat.title || '', company: '', read: read || READ.YES, row: sh.getLastRow() };
}

// ---------- кого читать в личных чатах ----------

function readButtons_(id) {
  return { inline_keyboard: [[
    { text: '✅ Записывать', callback_data: 'r:' + READ.YES + ':' + id },
    { text: '⛔ Не записывать', callback_data: 'r:' + READ.NO + ':' + id },
  ]] };
}

/** Первый разговор с новым собеседником: спрашиваем владельца, записывать ли. */
function askAboutChat_(id, name, firstText) {
  const owner = PropertiesService.getScriptProperties().getProperty('OWNER_ID');
  if (!owner) return;
  tgCall_('sendMessage', { chat_id: owner, reply_markup: readButtons_(id), text:
    'Новый личный чат: ' + name + '\n«' + String(firstText).slice(0, 200) + '»\n\n' +
    'Записывать кадровые события из переписки с этим человеком? Пока вы не ответите, сообщения ждут и не разбираются.' });
}

/** Меняет «Читать» у чата. «Нет» — ещё и стирает его сырые сообщения с листа «Сообщения» (записанные события остаются). */
function setRead_(id, read, chats) {
  const info = chats[id];
  if (!info) return false;
  SpreadsheetApp.getActive().getSheetByName(SHEET_CHATS).getRange(info.row, 5).setValue(read);
  info.read = read;
  if (read === READ.NO) {
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_MESSAGES);
    const vals = sh.getDataRange().getValues();
    for (let r = vals.length - 1; r >= 1; r--) if (String(vals[r][2]) === String(id)) sh.deleteRow(r + 1);
  }
  return true;
}

function personalChats_(chats) {
  return Object.keys(chats).filter(isPersonalChat_).map(id => Object.assign({ id: id }, chats[id]));
}

function contactsKeyboard_(chats) {
  const mark = { [READ.YES]: '✅', [READ.NO]: '⛔', [READ.ASK]: '❔' };
  return { inline_keyboard: personalChats_(chats).slice(-60).map(c => [{
    text: mark[c.read] + ' ' + String(c.title).replace(/^Личный: /, '').slice(0, 40),
    callback_data: 't:' + c.id,
  }]) };
}

/** /kontakty — список личных чатов с кнопками: нажатие переключает «записывать / не записывать». */
function sendContacts_() {
  const owner = PropertiesService.getScriptProperties().getProperty('OWNER_ID');
  const chats = chatMap_();
  if (!personalChats_(chats).length) {
    tgCall_('sendMessage', { chat_id: owner, text: 'Личных чатов пока нет: собеседник появится, когда напишет вам или вы ему.' });
    return;
  }
  tgCall_('sendMessage', { chat_id: owner, reply_markup: contactsKeyboard_(chats), text:
    'Личные чаты: ✅ записываю, ⛔ не записываю, ❔ ждёт вашего ответа.\n' +
    'Нажмите на человека, чтобы переключить. Полный список — на листе «Чаты», колонка «Читать».' });
}

function onButton_(q, chats) {
  const owner = PropertiesService.getScriptProperties().getProperty('OWNER_ID');
  if (String(q.from.id) !== owner) { tgCall_('answerCallbackQuery', { callback_query_id: q.id }); return; }
  const parts = String(q.data || '').split(':');
  const id = parts.slice(-1)[0];
  const info = chats[id];
  if (!info) { tgCall_('answerCallbackQuery', { callback_query_id: q.id, text: 'Этого чата уже нет в таблице' }); return; }
  const name = String(info.title).replace(/^Личный: /, '');
  if (parts[0] === 'r') {            // ответ на вопрос о новом собеседнике
    const read = parts[1] === READ.NO ? READ.NO : READ.YES;
    setRead_(id, read, chats);
    tgCall_('editMessageText', { chat_id: q.message.chat.id, message_id: q.message.message_id, text:
      name + ': ' + (read === READ.YES ? '✅ записываю.' : '⛔ не записываю, сообщения стёрты.') +
      '\nПередумать — /kontakty.' });
  } else if (parts[0] === 't') {     // переключатель в /kontakty
    const read = info.read === READ.YES ? READ.NO : READ.YES;
    setRead_(id, read, chats);
    tgCall_('editMessageReplyMarkup', { chat_id: q.message.chat.id, message_id: q.message.message_id,
      reply_markup: contactsKeyboard_(chats) });
    tgCall_('answerCallbackQuery', { callback_query_id: q.id, text: name + ': ' + (read === READ.YES ? 'записываю' : 'не записываю') });
    return;
  }
  tgCall_('answerCallbackQuery', { callback_query_id: q.id });
}

// ---------- разбор через Claude ----------

function processNow() { process(); SpreadsheetApp.getActive().toast('Готово: новые сообщения разобраны.', 'Бот'); }

function process() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(60000)) return;
  try {
    const props = PropertiesService.getScriptProperties();
    if (!props.getProperty('OPENROUTER_API_KEY')) return;
    const ss = SpreadsheetApp.getActive();
    const msgSheet = ss.getSheetByName(SHEET_MESSAGES);
    const all = msgSheet.getDataRange().getValues();
    const chats = chatMap_();
    const people = peopleMap_();

    // строки по чатам: индекс строки в листе нужен, чтобы отметить «разобрано»
    const byChat = {};
    for (let i = 1; i < all.length; i++) {
      const chatId = String(all[i][2]);
      (byChat[chatId] = byChat[chatId] || []).push({ row: i + 1, v: all[i] });
    }

    const eventsSheet = ss.getSheetByName(SHEET_EVENTS);
    Object.keys(byChat).forEach(chatId => {
      const list = byChat[chatId];
      if (chatId !== 'owner' && chats[chatId] && chats[chatId].read !== READ.YES) return; // «Нет» или ждёт ответа
      const fresh = list.filter(x => !x.v[9]).slice(0, BATCH_MESSAGES);
      if (!fresh.length) return;
      const firstFresh = list.indexOf(fresh[0]);
      const context = list.slice(Math.max(0, firstFresh - CONTEXT_MESSAGES), firstFresh);
      const info = chats[chatId] || {};
      // в личных чатах название — имя собеседника, а не компания: берём только то, что указано на листе «Чаты»
      const company = chatId === 'owner' ? '' :
        isPersonalChat_(chatId) ? (info.company || (people[chatId] || {}).company || '') : (info.company || info.title || fresh[0].v[3]);

      let events;
      try {
        events = extractEvents_(company, fresh[0].v[3], context, fresh, props, people);
      } catch (e) {
        props.setProperty('LAST_ERROR', new Date().toISOString() + ' ' + e.message);
        return; // сообщения остаются неразобранными, попробуем в следующий раз
      }

      const byId = {};
      fresh.forEach(x => { byId[x.v[4]] = x.v; });
      const now = new Date();
      const rows = events.map(ev => {
        const src = ev.message_ids.map(id => byId[id]).filter(Boolean);
        const first = src[0] || fresh[0].v;
        const link = chatId === 'owner' ? '' : messageLink_(chatId, info.username, first[4]);
        return [first[1], ev.company || company, ev.type, ev.employee, ev.summary, ev.dates,
          ev.approved_by, ev.status, ev.quote, link, first[3], now];
      });
      if (rows.length) eventsSheet.getRange(eventsSheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
      fresh.forEach(x => msgSheet.getRange(x.row, 10).setValue(now));
    });
  } finally {
    lock.releaseLock();
  }
}

function formatMessage_(v, people) {
  const d = Utilities.formatDate(new Date(v[1]), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  return '[id=' + v[4] + ' | ' + d + ' | ' + personLabel_(people[String(v[10] || '')], v[5]) +
    (v[7] ? ' | ответ на id=' + v[7] : '') +
    (v[8] ? ' | переслано от: ' + v[8] : '') + ']\n' + v[6];
}

function extractEvents_(company, chatTitle, context, fresh, props, people) {
  const owner = props.getProperty('OWNER_NAME') || 'владелец бота';
  const system =
    'Ты помогаешь юристу вести кадровый учёт по её переписке в Telegram: личным чатам и рабочим группам. Юрист — ' + owner + '. ' +
    'Она работает с несколькими компаниями, и важные решения теряются в переписке.\n\n' +
    'Из НОВЫХ сообщений выпиши кадровые события:\n' +
    '- Отгул, Отпуск, Больничный — кто, на какие даты, кто согласовал;\n' +
    '- Повышение / изменение условий — должность, зарплата, график, с какой даты, кто решил;\n' +
    '- Найм, Увольнение — кто, с какой даты, кто решил;\n' +
    '- Поручение юристу — любая просьба или задача юристу: что сделать, от кого, срок;\n' +
    '- Другое кадровое — договоры, согласия, дисциплинарные вопросы и прочее, что юристу нужно оформить или знать.\n\n' +
    'Правила:\n' +
    '- Одно событие — одна запись. Если согласование пришло ответом на просьбу, это одно событие со статусом «Согласовано», ' +
    'а в message_ids — id просьбы и id ответа.\n' +
    '- Прошлые сообщения даны только для контекста: событие из них не записывай, если только новое сообщение его не меняет ' +
    '(например, согласование отгула, о котором просили раньше).\n' +
    '- Не выдумывай: если даты, сотрудник или согласующий не названы, пиши пустую строку. Статус «Неясно», если непонятно, чем кончилось.\n' +
    '- Болтовня, рабочие задачи без кадрового смысла, шутки — не события. Нет событий — верни пустой список.\n' +
    '- quote — дословная короткая цитата из сообщения, по которой видно событие.\n' +
    '- company — пустая строка, если компания чата известна. Если компания неизвестна (личный чат без указанной компании, ' +
    'пересланные сообщения), назови компанию, только если она прямо упомянута в тексте.\n' +
    '- employee и approved_by — ФИО из справочника людей, если человек узнаётся: по автору сообщения, нику, имени, уменьшительному имени ' +
    'или должности («бухгалтер», «Саша из продаж»). Если не узнаётся — как назван в тексте. Не угадывай между двумя похожими людьми: ' +
    'тогда как в тексте.\n' +
    '- Если компания чата неизвестна, а сотрудник есть в справочнике с компанией, company — его компания.\n' +
    '- В личном чате сообщения пишут двое: собеседник и сама юрист. Её ответ «ок», «согласовано» и т. п. — это решение по просьбе собеседника.\n' +
    '- Пиши по-русски, даты — в формате ДД.ММ.ГГГГ.';

  const user =
    (/^Личный: /.test(chatTitle) ? 'Личный чат с ' + chatTitle.replace(/^Личный: /, '') : 'Чат: «' + chatTitle + '»') +
    (company ? ', компания: ' + company : ', компания неизвестна') + '.\n\n' +
    (peopleDirectory_(people) ? 'СПРАВОЧНИК ЛЮДЕЙ (ФИО, должность, компания, как зовут в Telegram):\n' + peopleDirectory_(people) + '\n\n' : '') +
    (context.length ? 'ПРОШЛЫЕ СООБЩЕНИЯ (контекст):\n' + context.map(x => formatMessage_(x.v, people)).join('\n\n') + '\n\n' : '') +
    'НОВЫЕ СООБЩЕНИЯ:\n' + fresh.map(x => formatMessage_(x.v, people)).join('\n\n');

  const schema = {
    type: 'object',
    properties: {
      events: {
        type: 'array',
        items: {
          type: 'object',
          properties: {
            message_ids: { type: 'array', items: { type: 'integer' } },
            type: { type: 'string', enum: TYPES },
            employee: { type: 'string' },
            summary: { type: 'string' },
            dates: { type: 'string' },
            approved_by: { type: 'string' },
            status: { type: 'string', enum: STATUSES },
            quote: { type: 'string' },
            company: { type: 'string' },
          },
          required: ['message_ids', 'type', 'employee', 'summary', 'dates', 'approved_by', 'status', 'quote', 'company'],
          additionalProperties: false,
        },
      },
    },
    required: ['events'],
    additionalProperties: false,
  };

  // OpenRouter: OpenAI-совместимый API; если основная модель недоступна, OpenRouter сам пробует запасную
  const res = UrlFetchApp.fetch('https://openrouter.ai/api/v1/chat/completions', {
    method: 'post',
    contentType: 'application/json',
    muteHttpExceptions: true,
    headers: {
      Authorization: 'Bearer ' + props.getProperty('OPENROUTER_API_KEY'),
      'X-Title': 'HR log bot',
    },
    payload: JSON.stringify({
      models: [MODEL, MODEL_FALLBACK],
      max_tokens: 16000,
      messages: [{ role: 'system', content: system }, { role: 'user', content: user }],
      response_format: { type: 'json_schema', json_schema: { name: 'hr_events', strict: true, schema: schema } },
      provider: { require_parameters: true }, // только провайдеры, которые соблюдают json_schema
    }),
  });

  const code = res.getResponseCode();
  const body = res.getContentText();
  if (code !== 200) throw new Error('OpenRouter ' + code + ': ' + body.slice(0, 300));
  const data = JSON.parse(body);
  if (data.error) throw new Error('OpenRouter: ' + JSON.stringify(data.error).slice(0, 300));
  const choice = (data.choices || [])[0] || {};
  const msg = choice.message || {};
  if (msg.refusal) throw new Error('Claude отказался разбирать чат «' + chatTitle + '»');
  if (choice.finish_reason === 'length') throw new Error('Ответ Claude обрезан (чат «' + chatTitle + '»)');
  return JSON.parse(msg.content || '{}').events || [];
}

// ---------- утренняя сводка ----------

function digest() {
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('OWNER_ID')) return;
  const ss = SpreadsheetApp.getActive();
  const rows = ss.getSheetByName(SHEET_EVENTS).getDataRange().getValues().slice(1);
  const since = new Date(Number(props.getProperty('LAST_DIGEST') || 0));
  const tz = Session.getScriptTimeZone();
  const fmt = d => d instanceof Date ? Utilities.formatDate(d, tz, 'dd.MM') : '';

  const fresh = rows.filter(r => r[11] instanceof Date && r[11] > since && r[2] !== 'Поручение юристу');
  const open = rows.filter(r => r[2] === 'Поручение юристу' && r[7] !== 'Выполнено' && r[7] !== 'Отклонено');

  const line = r => '• ' + (r[1] ? r[1] + ' — ' : '') + [r[3], r[4]].filter(Boolean).join(': ') +
    (r[5] ? ' (' + r[5] + ')' : '') + (r[7] ? ' — ' + r[7].toLowerCase() : '') + (r[9] ? '\n  ' + r[9] : '');

  const parts = [];
  if (open.length) {
    parts.push('Открытые поручения вам (' + open.length + '):\n' +
      open.map(r => line(r) + (r[6] ? '\n  от: ' + r[6] : '') + ' · ' + fmt(r[0])).join('\n'));
  }
  if (fresh.length) {
    const byType = {};
    fresh.forEach(r => (byType[r[2]] = byType[r[2]] || []).push(r));
    parts.push('Новое с прошлой сводки:\n' + Object.keys(byType).map(t => t + ':\n' + byType[t].map(line).join('\n')).join('\n\n'));
  }
  const ppl = peopleMap_();
  const noFio = Object.keys(ppl).filter(id => !ppl[id].fio && id !== props.getProperty('OWNER_ID')).length;
  // напоминаем не чаще раза в неделю
  if (noFio && new Date().getDay() === 1) parts.push('В справочнике «Люди» без ФИО: ' + noFio + '. Заполните ФИО, должность и компанию — так записи будут точнее.');
  const waiting = personalChats_(chatMap_()).filter(c => c.read === READ.ASK);
  if (waiting.length) parts.push('Ждут вашего решения, записывать ли (' + waiting.length + '): ' +
    waiting.map(c => String(c.title).replace(/^Личный: /, '')).join(', ') + '. Ответьте кнопками выше или через /kontakty.');
  const err = props.getProperty('LAST_ERROR');
  if (err) parts.push('⚠️ Последняя ошибка бота: ' + err);

  sendToOwner_(parts.length ? 'Доброе утро! Кадровая сводка.\n\n' + parts.join('\n\n') +
    '\n\nВсё — в таблице: ' + ss.getUrl() : 'Доброе утро! Новых кадровых событий нет, открытых поручений нет.');
  props.setProperty('LAST_DIGEST', String(Date.now()));
  props.deleteProperty('LAST_ERROR');
}
