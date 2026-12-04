/**
 * «Цифрова учительська» — скрипт Google Таблиці
 * Автор: Галина Гайдай
 *
 * 1. Вставте цей код у Розширення → Apps Script (замість усього, що там є).
 * 2. Оберіть функцію setup і натисніть «Виконати» (один раз). Дозвольте доступ.
 * 2а. У вкладці «Коди» в стовпчику «Роль» напишіть «авторка» у рядку зі своїм кодом —
 *     тоді на сайті з'явиться «Кабінет авторки». Учасницям цей стовпчик лишайте порожнім.
 * 3. Розгортання → Нове розгортання → Веб-застосунок:
 *    Виконувати від імені: Я; Доступ: Усі. Скопіюйте адресу /exec у сайт (API_URL).
 */

const MAX_DEVICES = 2;          // на скількох пристроях можна користуватися одним кодом
const FOLDER_NAME = 'Цифрова учительська — фото';

const SHEETS = {
  'Коди':      ['Код', 'Імʼя', 'Дійсний до', 'Активний', 'Пристрої', 'Останній вхід', 'Роль'],
  'Рецепти':   ['id', 'Назва', 'Опис', 'Предмет', 'Клас', 'Тип', 'Платформа', 'Кількість', 'Промпт', 'Порада', 'Картинка', 'Показати'],
  'Уроки':     ['id', 'Назва', 'Опис', 'Платформа', 'Кроки', 'Картинка', 'Відео', 'Показати'],
  'Челенджі':  ['id', 'Назва', 'Завдання', 'До дати', 'Активний', 'Посилання обовʼязкове'],
  'Запитання': ['Дата', 'Код', 'Імʼя', 'Тип', 'Текст', 'Промпт', 'Фото', 'Відповідь', 'Для всіх'],
  'Роботи':    ['id', 'Дата', 'Код', 'Імʼя', 'Назва', 'Опис', 'Фото', 'Челендж', 'Схвалено', 'Вподобання', 'Урок', 'Переможниця', 'Посилання', 'Коментар'],
  'Бали':      ['Дата', 'Код', 'Імʼя', 'За що', 'Бали', 'Ключ'],
  'Проєкти':   ['id', 'Назва', 'Опис', 'Обкладинка', 'Вступ', 'Показати', 'Дата'],
  'Адвент':    ['День', 'Авторка', 'Назва', 'Стан', 'Посилання'],
  'Частини':   ['Проєкт', '№', 'Назва', 'Авторка', 'Текст', 'Ілюстрації', 'Відповіді', 'Пароль'],
  'Мапа':      ['Область', 'Хто', 'Імʼя', 'Тема', 'Стан', 'Коли']
};
const MAP_REGIONS = ['Київська', 'м. Київ', 'Житомирська', 'Чернігівська', 'Сумська', 'Черкаська', 'Вінницька', 'Кіровоградська', 'Полтавська',
  'Дніпропетровська', 'Харківська', 'Донецька', 'Луганська', 'Одеська', 'Миколаївська', 'Херсонська', 'Запорізька', 'Автономна Республіка Крим',
  'Львівська', 'Волинська', 'Рівненська', 'Тернопільська', 'Хмельницька', 'Івано-Франківська', 'Закарпатська', 'Чернівецька'];

/* ---------- одноразове налаштування ---------- */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEETS).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    const head = SHEETS[name];
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#E4F3FD');
      sh.setFrozenRows(1);
    }
  });
  // приклади рядків, щоб було видно формат
  const codes = ss.getSheetByName('Коди');
  if (codes.getLastRow() === 1) codes.appendRow(['TEST1', 'Галина Гайдай', addDays(new Date(), 365), 'так', '', '', 'авторка']);
  const rec = ss.getSheetByName('Рецепти');
  if (rec.getLastRow() === 1) rec.appendRow(['r1', 'Картки для уроку', 'Готовий промпт для створення наочного матеріалу', 'Природа', 'Початкова школа', 'Картки', 'Gemini', '4 картки',
    'Створи 4 яскраві картки для уроку про природу. На кожній — один обʼєкт, його назва та короткий факт. Використай прості форми й великі літери.',
    'Змініть тему під свій урок', '', 'так']);
  const les = ss.getSheetByName('Уроки');
  if (les.getLastRow() === 1) les.appendRow(['l1', 'Розмальовка в Gemini за 5 хвилин', 'Від промпту до аркуша для друку', 'Gemini',
    'Відкрийте Gemini :: Зайдіть на gemini.google.com і увійдіть у свій Google-акаунт.\nВізьміть рецепт :: Скопіюйте рецепт розмальовки з Методичної скарбнички.\nЗбережіть і роздрукуйте :: Завантажте зображення та роздрукуйте на А4.',
    '', '', 'так']);
  const ch = ss.getSheetByName('Челенджі');
  if (ch.getLastRow() === 1) ch.appendRow(['c1', 'Челендж тижня', 'Створіть завдання, яке здивує учнів', addDays(new Date(), 7), 'так']);
  folder_();
  SpreadsheetApp.getActive().toast('Готово! Тепер зробіть розгортання веб-застосунку.');
}

/* ---------- вхідна точка ---------- */
function doGet() {
  return json_({ ok: true, message: 'Цифрова учительська працює' });
}

function doPost(e) {
  let p;
  try { p = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, message: 'Неправильний запит' }); }
  try {
    const action = p.action;
    if (action === 'login') return json_(login_(p));
    // окрема сторінка «Мапа зимових див» (mapa.html) — без коду доступу
    if (action === 'mapPublic')        return json_({ ok: true, map: mapPub_(p.token) });
    if (action === 'mapClaimPublic')   return json_(mapClaimPub_(p));
    if (action === 'mapReleasePublic') return json_(mapReleasePub_(p));
    ensureSchema_();
    const user = auth_(p);
    if (!user.ok) return json_({ ok: false, error: 'auth', message: user.message });
    if (/^admin/.test(action) && user.role !== 'admin') return json_({ ok: false, message: 'Ця дія доступна лише авторці' });
    switch (action) {
      case 'adminAddRecipe':    return json_(adminAddRecipe_(p));
      case 'adminOverview':     return json_(adminOverview_());
      case 'adminRecipes':      return json_(adminRecipes_());
      case 'adminUpdateRecipe': return json_(adminUpdateRecipe_(p));
      case 'adminAddLesson':    return json_(adminAddLesson_(p));
      case 'adminLessons':      return json_(adminLessons_());
      case 'adminUpdateLesson': return json_(adminUpdateLesson_(p));
      case 'adminDelete':       return json_(adminDelete_(p));
      case 'adminProjects':     return json_(adminProjects_());
      case 'adminSetAdvent':    return json_(adminSetAdvent_(p));
      case 'adminSetWinter':    { const m = ['auto','on','off'].indexOf(p.mode) >= 0 ? p.mode : 'auto'; PropertiesService.getScriptProperties().setProperty('winter_mode', m); return json_({ ok: true, mode: m }); }
      case 'adminAdvent':       return json_({ ok: true, items: advent_(), show: PropertiesService.getScriptProperties().getProperty('advent_show') !== 'ні' });
      case 'adminAddProject':   return json_(adminAddProject_(p));
      case 'adminUpdateProject': return json_(adminUpdateProject_(p));
      case 'adminSetChallenge': return json_(adminSetChallenge_(p));
      case 'adminQuestions':    return json_(adminQuestions_());
      case 'adminAnswer':       return json_(adminAnswer_(p));
      case 'adminWorks':        return json_(adminWorks_(p));
      case 'adminApprove':      return json_(adminApprove_(p));
      case 'adminComment':      return json_(adminComment_(p));
      case 'adminDeleteWork':   return json_(adminDeleteWork_(p));
      case 'adminWinner':       return json_(adminWinner_(p));
      case 'adminRating':       return json_(rating_(user, true));
      case 'progress':      return json_(progress_(p, user));
      case 'rating':        return json_(rating_(user, false));
      case 'data':          return json_(data_(user));
      case 'ask':           return json_(ask_(p, user));
      case 'myQuestions':   return json_(myQuestions_(user));
      case 'publicAnswers': return json_(publicAnswers_());
      case 'submitWork':    return json_(submitWork_(p, user));
      case 'gallery':       return json_(gallery_());
      case 'myWorks':       return json_(myWorks_(user));
      case 'myEditWork':    return json_(myEditWork_(p, user));
      case 'myDeleteWork':  return json_(myDeleteWork_(p, user));
      case 'like':          return json_(like_(p));
    }
    return json_({ ok: false, message: 'Невідома дія' });
  } catch (err) {
    return json_({ ok: false, message: 'Помилка: ' + err.message });
  }
}

/* ---------- коди доступу ---------- */
function findCode_(code) {
  const sh = sheet_('Коди');
  const rows = sh.getDataRange().getValues();
  code = String(code || '').trim().toUpperCase();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim().toUpperCase() === code && code) return { sh, row: i + 1, r: rows[i] };
  }
  return null;
}
function checkRow_(f) {
  if (!f) return { ok: false, message: 'Код не знайдено. Перевірте, чи правильно ви його ввели.' };
  if (!isYes_(f.r[3])) return { ok: false, message: 'Код вимкнено. Напишіть Галині в Telegram.' };
  const until = f.r[2];
  if (until) {
    const d = new Date(until); d.setHours(23, 59, 59);
    if (d < new Date()) return { ok: false, message: 'Термін дії коду закінчився. Продовжте підписку, щоб повернутися.' };
  }
  return { ok: true };
}
function login_(p) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const f = findCode_(p.code);
    const c = checkRow_(f); if (!c.ok) return c;
    const dev = String(p.device || '');
    const list = String(f.r[4] || '').split(',').map(s => s.trim()).filter(Boolean);
    if (dev && list.indexOf(dev) < 0) {
      if (list.length >= MAX_DEVICES) return { ok: false, message: 'Цей код уже використовується на ' + MAX_DEVICES + ' пристроях. Напишіть Галині, щоб скинути пристрої.' };
      list.push(dev);
      f.sh.getRange(f.row, 5).setValue(list.join(', '));
    }
    f.sh.getRange(f.row, 6).setValue(new Date());
    return { ok: true, name: String(f.r[1] || 'Учасниця'), validTo: f.r[2] ? iso_(f.r[2]) : '', role: role_(f.r[6]) };
  } finally { lock.releaseLock(); }
}
function auth_(p) {
  const f = findCode_(p.code);
  const c = checkRow_(f); if (!c.ok) return c;
  const list = String(f.r[4] || '').split(',').map(s => s.trim());
  if (list.indexOf(String(p.device || '')) < 0) return { ok: false, message: 'Увійдіть знову на цьому пристрої.' };
  return { ok: true, code: String(f.r[0]).trim().toUpperCase(), name: String(f.r[1] || 'Учасниця'), validTo: f.r[2] ? iso_(f.r[2]) : '', role: role_(f.r[6]) };
}

/* ---------- матеріали ---------- */
function data_(user) {
  const adm = user.role === 'admin';
  const recipes = rows_('Рецепти').filter(r => adm || isYes_(r['Показати'])).map(r => ({
    hidden: !isYes_(r['Показати']),
    id: String(r['id']), title: r['Назва'], desc: r['Опис'], subject: r['Предмет'], grade: r['Клас'], type: r['Тип'],
    platform: r['Платформа'], count: r['Кількість'], prompt: r['Промпт'], tip: r['Порада'], img: img_(r['Картинка'])
  }));
  const lessons = rows_('Уроки').filter(r => adm || isYes_(r['Показати'])).map(r => ({
    hidden: !isYes_(r['Показати']),
    id: String(r['id']), title: r['Назва'], desc: r['Опис'], platform: r['Платформа'], img: img_(r['Картинка']), video: r['Відео'],
    steps: steps_(r['Кроки'])
  }));
  const ch = rows_('Челенджі').filter(r => isYes_(r['Активний'])).pop();
  const challenge = ch ? { id: String(ch['id']), title: ch['Назва'] || 'Челендж тижня', desc: ch['Завдання'], until: untilOut_(ch['До дати']), needLink: isYes_(ch['Посилання обовʼязкове']) } : null;
  const projects = projects_(adm);
  const advShow = PropertiesService.getScriptProperties().getProperty('advent_show') !== 'ні';
  const advent = (advShow || adm) ? advent_() : [];
  const winter = PropertiesService.getScriptProperties().getProperty('winter_mode') || 'auto';
  return { ok: true, name: user.name, validTo: user.validTo, role: user.role, recipes, lessons, projects, challenge, advent, advShow, winter };
}

/* ---------- скринька запитань ---------- */
function ask_(p, user) {
  const text = String(p.text || '').slice(0, 2000).trim();
  if (!text) return { ok: false, message: 'Порожнє запитання' };
  const photo = p.photo ? savePhoto_(p.photo, 'запитання_' + user.code) : '';
  sheet_('Запитання').appendRow([new Date(), user.code, user.name, String(p.type || ''), text, String(p.prompt || '').slice(0, 20000), photo, '', '']);
  return { ok: true };
}
function myQuestions_(user) {
  const items = rows_('Запитання').filter(r => String(r['Код']).trim().toUpperCase() === user.code).map(q_).reverse();
  return { ok: true, items };
}
function publicAnswers_() {
  const items = rows_('Запитання').filter(r => isYes_(r['Для всіх']) && String(r['Відповідь']).trim()).map(q => {
    const o = q_(q); o.prompt = ''; o.photo = ''; return o;
  }).reverse();
  return { ok: true, items };
}
function q_(r) {
  return { date: r['Дата'] ? iso_(r['Дата']) : '', type: r['Тип'], text: r['Текст'], prompt: r['Промпт'], photo: r['Фото'], answer: String(r['Відповідь'] || '') };
}

/* ---------- дошка досягнень ---------- */
function submitWork_(p, user) {
  const title = String(p.title || '').slice(0, 80).trim();
  if (!title || !p.photo) return { ok: false, message: 'Потрібні назва і фото' };
  const lesson = String(p.lesson || '').slice(0, 120).trim();
  let link = String(p.link || '').trim().slice(0, 500);
  if (link && !/^https?:\/\//i.test(link)) link = 'https://' + link;
  if (p.challenge && !link) { const chr = rows_('Челенджі').filter(r => isYes_(r['Активний'])).pop(); if (chr && isYes_(chr['Посилання обовʼязкове'])) return { ok: false, message: 'Для цього челенджу потрібне посилання на роботу' }; }
  // перевірка дублікатів: до збереження фото і ще раз під замком, щоб подвійне натискання чи два пристрої не створили дві роботи
  const dupMsg = () => {
    if (user.role === 'admin') return '';
    const mine = rows_('Роботи').filter(r => String(r['Код']).trim().toUpperCase() === user.code && wst_(r['Схвалено']) !== 'no');
    if (p.challenge) { const cid = curChallengeId_(); if (mine.some(r => String(r['Челендж']).trim() === cid)) return 'Ви вже надіслали роботу на цей челендж. На один челендж — одна робота.'; }
    else if (lesson && mine.some(r => String(r['Урок']).trim() === lesson)) return 'Ви вже надіслали практичне завдання до цього уроку. До одного уроку — одна робота.';
    return '';
  };
  let m = dupMsg(); if (m) return { ok: false, message: m };
  const photo = savePhoto_(p.photo, 'робота_' + user.code);
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    m = dupMsg(); if (m) return { ok: false, message: m };
    const id = 'w' + new Date().getTime();
    sheet_('Роботи').appendRow([id, new Date(), user.code, user.name, title, String(p.desc || '').slice(0, 400), photo, p.challenge ? curChallengeId_() : '', '', 0, p.challenge ? '' : lesson, '', link]);
    SpreadsheetApp.flush();
    return { ok: true };
  } finally { lock.releaseLock(); }
}
function wst_(x) { const s = String(x || '').trim(); return s === '' ? 'new' : isYes_(s) ? 'ok' : /^(ні|no)$/i.test(s) ? 'no' : 'hid'; }
function w_(r) {
  return { id: String(r['id']), date: r['Дата'] ? iso_(r['Дата']) : '', name: String(r['Імʼя'] || '').split(' ')[0], title: r['Назва'], desc: r['Опис'],
    photo: r['Фото'], challenge: chal_(r['Челендж']), chId: /^c\w+$/.test(String(r['Челендж']).trim()) ? String(r['Челендж']).trim() : '', approved: isYes_(r['Схвалено']), likes: Number(r['Вподобання']) || 0,
    lesson: String(r['Урок'] || ''), winner: isYes_(r['Переможниця']), link: String(r['Посилання'] || ''), status: wst_(r['Схвалено']), rejected: wst_(r['Схвалено']) === 'no' };
}
function gallery_() {
  const items = rows_('Роботи').filter(r => isYes_(r['Схвалено'])).map(w_).reverse();
  return { ok: true, items: items.filter(w => w.winner).concat(items.filter(w => !w.winner)) };
}
function myWorks_(user) {
  return { ok: true, items: rows_('Роботи').filter(r => String(r['Код']).trim().toUpperCase() === user.code).map(r => { const w = w_(r); w.comment = String(r['Коментар'] || ''); return w; }).reverse() };
}
function ownWorkRow_(id, user) {
  const sh = sheet_('Роботи'); const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(id)) return String(v[i][2]).trim().toUpperCase() === user.code ? { sh: sh, i: i, row: v[i] } : null;
  return null;
}
function myEditWork_(p, user) {
  const title = String(p.title || '').trim().slice(0, 80);
  if (!title) return { ok: false, message: 'Вкажіть назву' };
  const w = ownWorkRow_(p.id, user); if (!w) return { ok: false, message: 'Роботу не знайдено' };
  let link = String(p.link || '').trim().slice(0, 500);
  if (link && !/^https?:\/\//i.test(link)) link = 'https://' + link;
  const photo = /^data:image\//.test(String(p.photo || '')) ? savePhoto_(p.photo, 'робота_' + user.code) : w.row[6];
  w.sh.getRange(w.i + 1, 5, 1, 3).setValues([[title, String(p.desc || '').trim().slice(0, 400), photo]]);
  w.sh.getRange(w.i + 1, 13).setValue(link);
  return { ok: true };
}
function myDeleteWork_(p, user) {
  if (!ownWorkRow_(p.id, user)) return { ok: false, message: 'Роботу не знайдено' };
  return adminDeleteWork_(p);
}
function like_(p) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = sheet_('Роботи'); const v = sh.getDataRange().getValues();
    for (let i = 1; i < v.length; i++) {
      if (String(v[i][0]) === String(p.id)) {
        const n = Math.max(0, (Number(v[i][9]) || 0) + (p.undo ? -1 : 1));
        sh.getRange(i + 1, 10).setValue(n); return { ok: true, likes: n };
      }
    }
    return { ok: false };
  } finally { lock.releaseLock(); }
}

/* ---------- кабінет авторки ---------- */
function role_(x) { return /^(авторка|автор|адмін|admin)$/i.test(String(x || '').trim()) ? 'admin' : 'member'; }
function cut_(x, n) { return String(x || '').trim().slice(0, n); }
function adminAddRecipe_(p) {
  const r = p.recipe || {};
  if (!cut_(r.title, 80) || !cut_(r.prompt, 20000)) return { ok: false, message: 'Потрібні назва і промпт' };
  const photo = p.photo ? savePhoto_(p.photo, 'рецепт') : '';
  sheet_('Рецепти').appendRow(['r' + new Date().getTime(), cut_(r.title, 80), cut_(r.desc, 140), cut_(r.subject, 40), cut_(r.grade, 40), cut_(r.type, 40),
    cut_(r.platform, 40), cut_(r.count, 30), cut_(r.prompt, 20000), cut_(r.tip, 140), photo, p.show ? 'так' : 'ні']);
  return { ok: true };
}
function adminOverview_() {
  const q = rows_('Запитання'), w = rows_('Роботи');
  const ch = rows_('Челенджі').filter(r => isYes_(r['Активний'])).pop();
  const members = sheet_('Коди').getDataRange().getValues().slice(1).filter(r => String(r[0]).trim()).map(r => ({
    code: String(r[0]).trim(), name: String(r[1] || ''), validTo: r[2] ? iso_(r[2]) : '', active: isYes_(r[3]),
    lastLogin: r[5] ? iso_(r[5]) : '', admin: role_(r[6]) === 'admin'
  }));
  return { ok: true,
    questionsWaiting: q.filter(r => !String(r['Відповідь'] || '').trim()).length,
    worksWaiting: w.filter(r => String(r['Схвалено']).trim() === '').length,
    recipes: rows_('Рецепти').filter(r => isYes_(r['Показати'])).length,
    challengeWorks: w.filter(r => ch ? String(r['Челендж']).trim() === String(ch['id']) : false).length,
    members };
}
function adminRecipes_() {
  const items = rows_('Рецепти').map(r => ({
    id: String(r['id']), title: r['Назва'], desc: r['Опис'], subject: r['Предмет'], grade: r['Клас'], type: r['Тип'],
    platform: r['Платформа'], count: r['Кількість'], prompt: r['Промпт'], tip: r['Порада'], img: img_(r['Картинка']), show: isYes_(r['Показати'])
  })).reverse();
  return { ok: true, items };
}
function adminUpdateRecipe_(p) {
  const r = p.recipe || {};
  if (!cut_(r.title, 80) || !cut_(r.prompt, 20000)) return { ok: false, message: 'Потрібні назва і промпт' };
  const sh = sheet_('Рецепти'); const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]) === String(p.id)) {
      const photo = p.photo ? savePhoto_(p.photo, 'рецепт') : v[i][10];
      sh.getRange(i + 1, 2, 1, 11).setValues([[cut_(r.title, 80), cut_(r.desc, 140), cut_(r.subject, 40), cut_(r.grade, 40), cut_(r.type, 40),
        cut_(r.platform, 40), cut_(r.count, 30), cut_(r.prompt, 20000), cut_(r.tip, 140), photo, p.show ? 'так' : 'ні']]);
      return { ok: true };
    }
  }
  return { ok: false, message: 'Рецепт не знайдено' };
}
function steps_(x) {
  const t = String(x || '').trim();
  if (t.charAt(0) === '[') { try { return JSON.parse(t).map(s => [String(s[0] || ''), String(s[1] || ''), String(s[2] || ''), String(s[3] || '')]); } catch (e) {} }
  return t.split('\n').map(s => s.trim()).filter(Boolean).map(s => {
    const i = s.indexOf('::'); return i >= 0 ? [s.slice(0, i).trim(), s.slice(i + 2).trim(), '', ''] : [s, '', '', ''];
  });
}
function packSteps_(arr) {
  const st = (arr || []).map(s => {
    let img = String(s[3] || '');
    if (/^data:image\//.test(img)) img = savePhoto_(img, 'урок');
    return [cut_(s[0], 80), cut_(s[1], 1500), cut_(s[2], 20000), img.slice(0, 500)];
  }).filter(s => s[0] || s[1] || s[2] || s[3]);
  return st.length ? JSON.stringify(st) : '';
}
function adminAddLesson_(p) {
  const l = p.lesson || {};
  const steps = packSteps_(l.steps);
  if (!cut_(l.title, 90) || !steps) return { ok: false, message: 'Потрібні назва і кроки' };
  const cover = /^data:image\//.test(String(l.cover || '')) ? savePhoto_(l.cover, 'урок_обкладинка') : '';
  sheet_('Уроки').appendRow(['l' + new Date().getTime(), cut_(l.title, 90), cut_(l.desc, 140), cut_(l.platform, 40), steps, cover, cut_(l.video, 300), p.show ? 'так' : 'ні']);
  return { ok: true };
}
function adminDelete_(p) {
  if (p.kind === 'project') {
    const lock = LockService.getScriptLock(); lock.waitLock(10000);
    try { const ok = deleteRows_('Проєкти', p.id); deleteRows_('Частини', p.id); return ok ? { ok: true } : { ok: false, message: 'Не знайдено' }; }
    finally { lock.releaseLock(); }
  }
  const name = p.kind === 'lesson' ? 'Уроки' : p.kind === 'recipe' ? 'Рецепти' : '';
  if (!name) return { ok: false, message: 'Невідомий тип' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = sheet_(name); const v = sh.getDataRange().getValues();
    for (let i = v.length - 1; i >= 1; i--) if (String(v[i][0]) === String(p.id)) { sh.deleteRow(i + 1); return { ok: true }; }
    return { ok: false, message: 'Не знайдено' };
  } finally { lock.releaseLock(); }
}
function adminLessons_() {
  return { ok: true, items: rows_('Уроки').map(r => ({ id: String(r['id']), title: r['Назва'], desc: r['Опис'], platform: r['Платформа'], img: img_(r['Картинка']),
    video: r['Відео'], steps: steps_(r['Кроки']), show: isYes_(r['Показати']) })).reverse() };
}
function adminUpdateLesson_(p) {
  const l = p.lesson || {};
  const steps = packSteps_(l.steps);
  if (!cut_(l.title, 90) || !steps) return { ok: false, message: 'Потрібні назва і кроки' };
  const sh = sheet_('Уроки'); const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]) === String(p.id)) {
      const cover = /^data:image\//.test(String(l.cover || '')) ? savePhoto_(l.cover, 'урок_обкладинка') : v[i][5];
      sh.getRange(i + 1, 2, 1, 7).setValues([[cut_(l.title, 90), cut_(l.desc, 140), cut_(l.platform, 40), steps, cover, cut_(l.video, 300), p.show ? 'так' : 'ні']]);
      return { ok: true };
    }
  }
  return { ok: false, message: 'Урок не знайдено' };
}
// термін челенджу: "2026-12-06T20:00" (київський час) ↔ дата в таблиці
function untilIn_(u) {
  u = String(u || '').trim(); if (!u) return '';
  try { return /T\d\d:\d\d/.test(u) ? Utilities.parseDate(u.slice(0, 16), 'Europe/Kiev', "yyyy-MM-dd'T'HH:mm") : Utilities.parseDate(u.slice(0, 10), 'Europe/Kiev', 'yyyy-MM-dd'); } catch (e) { return u; }
}
function untilOut_(v) {
  if (!v) return '';
  const d = new Date(v); if (isNaN(d)) return String(v);
  const t = Utilities.formatDate(d, 'Europe/Kiev', 'HH:mm');
  return Utilities.formatDate(d, 'Europe/Kiev', 'yyyy-MM-dd') + (t === '00:00' ? '' : 'T' + t);
}
function adminSetChallenge_(p) {
  const c = p.challenge || {};
  if (!cut_(c.desc, 1000)) return { ok: false, message: 'Опишіть завдання челенджу' };
  const sh = sheet_('Челенджі'); const n = sh.getLastRow();
  if (n > 1) sh.getRange(2, 5, n - 1, 1).setValue('');
  sh.appendRow(['c' + new Date().getTime(), cut_(c.title, 60) || 'Челендж тижня', cut_(c.desc, 1000), untilIn_(c.until), 'так', c.needLink ? 'так' : '']);
  return { ok: true };
}
function adminQuestions_() {
  const v = sheet_('Запитання').getDataRange().getValues(); const items = [];
  for (let i = v.length - 1; i >= 1; i--) {
    const r = v[i]; if (r.join('') === '') continue;
    items.push({ row: i + 1, date: r[0] ? iso_(r[0]) : '', name: r[2], type: r[3], text: r[4], prompt: r[5], photo: r[6], answer: String(r[7] || ''), public: isYes_(r[8]) });
    if (items.length >= 100) break;
  }
  return { ok: true, items };
}
function adminAnswer_(p) {
  const row = Number(p.row); const sh = sheet_('Запитання');
  if (!(row >= 2 && row <= sh.getLastRow())) return { ok: false, message: 'Запитання не знайдено' };
  sh.getRange(row, 8, 1, 2).setValues([[cut_(p.answer, 20000), p.public ? 'так' : '']]);
  return { ok: true };
}
function adminWorks_(p) {
  const st = r => wst_(r['Схвалено']);
  const all = rows_('Роботи'); const counts = { new: 0, ok: 0, off: 0, all: all.length };
  all.forEach(r => { const s = st(r); if (s === 'new' || s === 'ok') counts[s]++; else counts.off++; });
  const want = (p && p.status) || 'new';
  const items = all.filter(r => want === 'all' || st(r) === want || (want === 'off' && (st(r) === 'no' || st(r) === 'hid'))).map(r => {
    const w = w_(r); w.name = String(r['Імʼя'] || ''); w.status = st(r); w.comment = String(r['Коментар'] || ''); return w; }).reverse();
  return { ok: true, items: items, counts: counts };
}
// один ключ балів на челендж або на урок для кожної учасниці, тож дві роботи до одного уроку дають бали один раз
function workKey_(row) {
  const t = String(row[7] || '').trim();
  if (chal_(t)) return 'challenge:' + (/^c\w+$/.test(t) ? t : row[0]);
  return 'practice:' + String(row[10] || '').trim();
}
function adminDeleteWork_(p) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const ws = sheet_('Роботи'); const wv = ws.getDataRange().getValues();
    const row = wv.find((r, i) => i > 0 && String(r[0]) === String(p.id));
    if (!row) return { ok: false, message: 'Роботу не знайдено' };
    const code = String(row[2]).trim().toUpperCase(), wk = workKey_(row);
    // інша зарахована робота цієї ж учасниці з тим самим ключем зберігає бали
    const keepWk = wv.some((r, i) => i > 0 && String(r[0]) !== String(p.id) && String(r[2]).trim().toUpperCase() === code && (chal_(r[7]) || String(r[10] || '').trim()) && workKey_(r) === wk && ['ok', 'hid'].indexOf(wst_(r[8])) >= 0);
    deleteRows_('Роботи', p.id);
    const keys = ['challenge:' + p.id, 'practice:' + p.id, 'winner:' + p.id].concat(keepWk ? [] : [wk]);
    const sh = sheet_('Бали'); const v = sh.getDataRange().getValues();
    for (let i = v.length - 1; i >= 1; i--) if (String(v[i][1]).trim().toUpperCase() === code && keys.indexOf(String(v[i][5])) >= 0) sh.deleteRow(i + 1);
    return { ok: true };
  } finally { lock.releaseLock(); }
}
function adminApprove_(p) {
  const sh = sheet_('Роботи'); const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]) === String(p.id)) {
      const state = p.state || (p.approve ? 'show' : 'reject');
      if (typeof p.comment === 'string') sh.getRange(i + 1, 14).setValue(p.comment.trim().slice(0, 1000));
      sh.getRange(i + 1, 9).setValue(state === 'show' ? 'так' : state === 'hide' ? 'схвалено, не на дошці' : 'ні');
      if (state !== 'reject') {
        const code = String(v[i][2]).trim().toUpperCase(), name = v[i][3];
        if (chal_(v[i][7])) addPoints_(code, name, 'Робота на челендж: ' + v[i][4], 15, workKey_(v[i]));
        else if (String(v[i][10] || '').trim()) addPoints_(code, name, 'Практичне завдання: ' + v[i][10], 10, workKey_(v[i]));
      }
      return { ok: true };
    }
  }
  return { ok: false, message: 'Роботу не знайдено' };
}
function adminComment_(p) {
  const sh = sheet_('Роботи'); const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) if (String(v[i][0]) === String(p.id)) { sh.getRange(i + 1, 14).setValue(String(p.comment || '').trim().slice(0, 1000)); return { ok: true }; }
  return { ok: false, message: 'Роботу не знайдено' };
}
function adminWinner_(p) {
  const sh = sheet_('Роботи'); const v = sh.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][0]) === String(p.id)) {
      sh.getRange(i + 1, 12).setValue('так');
      addPoints_(String(v[i][2]).trim().toUpperCase(), v[i][3], 'Переможниця челенджу: ' + v[i][4], 20, 'winner:' + v[i][0]);
      return { ok: true };
    }
  }
  return { ok: false, message: 'Роботу не знайдено' };
}

/* ---------- спільні проєкти ---------- */
function projects_(all) {
  const parts = {};
  rows_('Частини').forEach(r => {
    const id = String(r['Проєкт']); (parts[id] = parts[id] || []).push({
      n: Number(r['№']) || 0, title: String(r['Назва'] || ''), author: String(r['Авторка'] || ''), text: String(r['Текст'] || ''),
      imgs: String(r['Ілюстрації'] || '').split('\n').map(u => img_(u)).filter(Boolean), answer: String(r['Відповіді'] || ''), password: String(r['Пароль'] || '') });
  });
  return rows_('Проєкти').filter(r => all || isYes_(r['Показати'])).map(r => ({
    id: String(r['id']), title: r['Назва'], desc: r['Опис'], cover: img_(r['Обкладинка']), intro: String(r['Вступ'] || ''),
    hidden: !isYes_(r['Показати']), show: isYes_(r['Показати']),
    parts: (parts[String(r['id'])] || []).sort((a, b) => a.n - b.n)
  })).reverse();
}
function adminProjects_() { return { ok: true, items: projects_(true) }; }
function saveParts_(id, parts) {
  const rows = (parts || []).map((x, i) => {
    const imgs = (x.imgs || []).map(u => /^data:image\//.test(String(u)) ? savePhoto_(u, 'проєкт') : String(u)).filter(Boolean).join('\n');
    return [id, i + 1, cut_(x.title, 90), cut_(x.author, 80), cut_(x.text, 45000), imgs, cut_(x.answer, 1500), cut_(x.password, 40)];
  }).filter(r => r[2] || r[4]);
  if (rows.length) { const sh = sheet_('Частини'); sh.getRange(sh.getLastRow() + 1, 1, rows.length, 8).setValues(rows); }
  return rows.length;
}
function deleteRows_(name, id) {
  const sh = sheet_(name); const v = sh.getDataRange().getValues(); let found = false;
  for (let i = v.length - 1; i >= 1; i--) if (String(v[i][0]) === String(id)) { sh.deleteRow(i + 1); found = true; }
  return found;
}
function adminAddProject_(p) {
  const x = p.project || {};
  if (!cut_(x.title, 90) || !(x.parts || []).length) return { ok: false, message: 'Потрібні назва і частини' };
  const id = 'p' + new Date().getTime();
  const cover = /^data:image\//.test(String(x.cover || '')) ? savePhoto_(x.cover, 'проєкт_обкладинка') : cut_(x.cover, 500);
  saveParts_(id, x.parts);
  sheet_('Проєкти').appendRow([id, cut_(x.title, 90), cut_(x.desc, 200), cover, cut_(x.intro, 5000), p.show ? 'так' : 'ні', new Date()]);
  return { ok: true, id: id };
}
function adminUpdateProject_(p) {
  const x = p.project || {};
  if (!cut_(x.title, 90) || !(x.parts || []).length) return { ok: false, message: 'Потрібні назва і частини' };
  const lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    const sh = sheet_('Проєкти'); const v = sh.getDataRange().getValues();
    for (let i = 1; i < v.length; i++) {
      if (String(v[i][0]) === String(p.id)) {
        const cover = /^data:image\//.test(String(x.cover || '')) ? savePhoto_(x.cover, 'проєкт_обкладинка') : v[i][3];
        deleteRows_('Частини', p.id); saveParts_(p.id, x.parts);
        sh.getRange(i + 1, 2, 1, 5).setValues([[cut_(x.title, 90), cut_(x.desc, 200), cover, cut_(x.intro, 5000), p.show ? 'так' : 'ні']]);
        return { ok: true };
      }
    }
    return { ok: false, message: 'Проєкт не знайдено' };
  } finally { lock.releaseLock(); }
}

/* ---------- адвент-календар ---------- */
const ADV_ST_ = { 'вільний': 'free', 'зайнято': 'taken', 'готове': 'ready' };
/* ---------- «Мапа зимових див» (окрема сторінка для Telegram) ----------
   Звільнити область: видаліть її рядок на аркуші «Мапа».
   Позначити роботу готовою: напишіть «готово» у стовпці «Стан». */
function mapTok_(t) { t = String(t || '').replace(/[^\w-]/g, '').slice(0, 40); return t.length >= 12 ? 'T:' + t : ''; }
function mapPub_(token) {
  const me = mapTok_(token);
  return rows_('Мапа').filter(r => MAP_REGIONS.indexOf(String(r['Область'])) >= 0).map(r => ({
    region: String(r['Область']), name: String(r['Імʼя'] || ''), title: String(r['Тема'] || ''),
    state: /готов/i.test(String(r['Стан'] || '')) ? 'ready' : 'taken', mine: !!me && String(r['Хто']) === me }));
}
function mapClaimPub_(p) {
  const region = String(p.region || ''), name = cut_(p.name, 60), me = mapTok_(p.token);
  if (MAP_REGIONS.indexOf(region) < 0) return { ok: false, message: 'Такої області немає' };
  if (name.length < 3) return { ok: false, message: 'Напишіть своє імʼя та прізвище' };
  if (!me) return { ok: false, message: 'Оновіть сторінку і спробуйте ще раз' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const all = rows_('Мапа');
    const taken = all.find(r => String(r['Область']) === region);
    if (taken) return { ok: false, message: 'Цю область уже взяла ' + taken['Імʼя'] + '. Оберіть іншу.', map: mapPub_(p.token) };
    const mine = all.find(r => String(r['Хто']) === me);
    if (mine) return { ok: false, message: 'Ви вже взяли: ' + mine['Область'] + '. Одна учасниця — одна область. Щоб змінити, спершу звільніть свою.', map: mapPub_(p.token) };
    sheet_('Мапа').appendRow([region, me, name, cut_(p.title, 160), 'зайнято', new Date()]);
    return { ok: true, map: mapPub_(p.token) };
  } finally { lock.releaseLock(); }
}
function mapReleasePub_(p) {
  const me = mapTok_(p.token); if (!me) return { ok: false, message: 'Звільнити можна лише свою область' };
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = sheet_('Мапа'), v = sh.getDataRange().getValues();
    let done = false;
    for (let i = v.length - 1; i >= 1; i--) if (String(v[i][0]) === String(p.region) && String(v[i][1]) === me) { sh.deleteRow(i + 1); done = true; }
    return done ? { ok: true, map: mapPub_(p.token) } : { ok: false, message: 'Звільнити можна лише свою область (з того самого телефона чи компʼютера, з якого брали)', map: mapPub_(p.token) };
  } finally { lock.releaseLock(); }
}
function advent_() {
  return rows_('Адвент').map(r => ({ day: Number(r['День']) || 0, author: String(r['Авторка'] || ''), title: String(r['Назва'] || ''),
    state: ADV_ST_[String(r['Стан'] || '').trim().toLowerCase()] || (String(r['Авторка'] || '').trim() ? 'taken' : 'free'), link: String(r['Посилання'] || '') })).filter(x => x.day >= 1 && x.day <= 24);
}
function adminSetAdvent_(p) {
  const back = { free: 'вільний', taken: 'зайнято', ready: 'готове' };
  const days = (p.days || []).filter(x => x && x.day >= 1 && x.day <= 24);
  const rows = []; for (let d = 1; d <= 24; d++) { const x = days.find(y => Number(y.day) === d) || {};
    rows.push([d, cut_(x.author, 80), cut_(x.title, 160), back[x.state] || (x.author ? 'зайнято' : 'вільний'), cut_(x.link, 500)]); }
  const sh = sheet_('Адвент'); sh.getRange(2, 1, 24, 5).setValues(rows);
  if (typeof p.show === 'boolean') PropertiesService.getScriptProperties().setProperty('advent_show', p.show ? 'так' : 'ні');
  return { ok: true };
}

/* ---------- бали й рейтинг ---------- */
const SCHEMA_V = '7';
function ensureSchema_() {
  // перевіряємо структуру таблиці лише раз після оновлення скрипта, а не на кожен запит
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('schema_v') === SCHEMA_V) return;
  ensureSchemaNow_();
  props.setProperty('schema_v', SCHEMA_V);
}
function ensureSchemaNow_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName('Бали')) {
    const sh = ss.insertSheet('Бали');
    sh.getRange(1, 1, 1, 6).setValues([SHEETS['Бали']]).setFontWeight('bold').setBackground('#E4F3FD'); sh.setFrozenRows(1);
  }
  ['Проєкти', 'Частини'].forEach(n => {
    if (!ss.getSheetByName(n)) { const sh = ss.insertSheet(n); sh.getRange(1, 1, 1, SHEETS[n].length).setValues([SHEETS[n]]).setFontWeight('bold').setBackground('#E4F3FD'); sh.setFrozenRows(1); }
  });
  if (!ss.getSheetByName('Адвент')) {
    const sh = ss.insertSheet('Адвент');
    sh.getRange(1, 1, 1, 5).setValues([SHEETS['Адвент']]).setFontWeight('bold').setBackground('#E4F3FD'); sh.setFrozenRows(1);
    const seed = {1: ['Ірина Семенова', 'Перший день зими: Снігова симетрія'], 2: ['Леся Ільніцька', 'Снігова ковдра для природи'], 3: ['Ірина Семенова', 'Секрет ажурної сніжинки: Паперова магія'],
      4: ['Ірина Семенова', 'Зимова пошта: Загадка загубленого листа'], 5: ['Ірина Семенова', 'Зимовий чарівний годинник: Втрачені хвилини'], 6: ['Лілія Гайдай', 'Чарівний день Святого Миколая'],
      7: ['Лариса Мукомела', 'Всесвітній день української хустки. Цікавинка «Барвиста берегиня»'], 8: ['Лариса Мукомела', 'День зимових загадок «Таємниці Снігової Королеви»'],
      9: ['Лариса Мукомела', 'День сніговика «Снігова математика»'], 10: ['Ірина Семенова', 'Снігові слова: Зимові родичі'], 11: ['Леся Ільніцька', 'Майстерня зимової казки']};
    const rows = []; for (let d = 1; d <= 24; d++) rows.push([d, seed[d] ? seed[d][0] : '', seed[d] ? seed[d][1] : '', seed[d] ? 'готове' : 'вільний', '']);
    sh.getRange(2, 1, 24, 5).setValues(rows);
  }
  const chs = ss.getSheetByName('Челенджі');
  if (chs && String(chs.getRange(1, 6).getValue()) !== 'Посилання обовʼязкове') chs.getRange(1, 6).setValue('Посилання обовʼязкове').setFontWeight('bold').setBackground('#E4F3FD');
  const w = ss.getSheetByName('Роботи');
  if (w && String(w.getRange(1, 11).getValue()) !== 'Урок') w.getRange(1, 11, 1, 2).setValues([['Урок', 'Переможниця']]).setFontWeight('bold').setBackground('#E4F3FD');
  if (w && String(w.getRange(1, 13).getValue()) !== 'Посилання') w.getRange(1, 13).setValue('Посилання').setFontWeight('bold').setBackground('#E4F3FD');
  if (w && String(w.getRange(1, 14).getValue()) !== 'Коментар') w.getRange(1, 14).setValue('Коментар').setFontWeight('bold').setBackground('#E4F3FD');
}
function addPoints_(code, name, why, n, key) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = sheet_('Бали'); const keys = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues() : [];
    if (keys.some(r => String(r[1]).trim().toUpperCase() === code && String(r[5]) === key)) return false;
    sh.appendRow([new Date(), code, name, why, n, key]);
    return true;
  } finally { lock.releaseLock(); }
}
function progress_(p, user) {
  if (p.kind === 'lesson') {
    const l = rows_('Уроки').find(r => String(r['id']) === String(p.id) && isYes_(r['Показати']));
    if (!l) return { ok: false, message: 'Урок не знайдено' };
    addPoints_(user.code, user.name, 'Урок пройдено: ' + l['Назва'], 5, 'lesson:' + l['id']);
  } else if (p.kind === 'trainer') {
    const names = { builder: 'Конструктор промпту', mistake: 'Знайди помилку', better: 'Який промпт кращий?', abc: 'Азбука ШІ',
      bg: 'Фон для презентації', image: 'Промпт для зображення', fill: 'Доповни промпт', verify: 'Перевір ШІ' };
    if (!names[p.id] || Number(p.pct) < 80) return { ok: false };
    addPoints_(user.code, user.name, 'Тренажер «' + names[p.id] + '»', 5, 'trainer:' + p.id);
  } else return { ok: false };
  return { ok: true };
}
function rating_(user, full) {
  const tz = 'Europe/Kiev', month = Utilities.formatDate(new Date(), tz, 'yyyy-MM');
  const names = {}; sheet_('Коди').getDataRange().getValues().slice(1).forEach(r => { if (String(r[0]).trim()) names[String(r[0]).trim().toUpperCase()] = { name: String(r[1] || ''), admin: role_(r[6]) === 'admin' }; });
  const sum = {}, total = {}, mine = [];
  rows_('Бали').forEach(r => {
    const c = String(r['Код']).trim().toUpperCase(), n = Number(r['Бали']) || 0;
    total[c] = (total[c] || 0) + n;
    if (r['Дата'] && Utilities.formatDate(new Date(r['Дата']), tz, 'yyyy-MM') === month) sum[c] = (sum[c] || 0) + n;
    if (c === user.code) mine.push({ date: iso_(r['Дата']), why: r['За що'], points: n });
  });
  const list = Object.keys(sum).filter(c => !(names[c] && names[c].admin)).map(c => ({ code: c, points: sum[c] })).sort((a, b) => b.points - a.points);
  const short = n => { const p = String(n || 'Учасниця').trim().split(/\s+/); return p[0] + (p[1] ? ' ' + p[1].charAt(0) + '.' : ''); };
  const top = list.slice(0, full ? 50 : 10).map((x, i) => ({ place: i + 1, name: full ? (names[x.code] || {}).name || x.code : short((names[x.code] || {}).name), points: x.points, me: x.code === user.code }));
  const myIdx = list.findIndex(x => x.code === user.code);
  return { ok: true, month: month, top: top, me: { month: sum[user.code] || 0, total: total[user.code] || 0, place: myIdx >= 0 ? myIdx + 1 : 0, history: mine.reverse().slice(0, 30) } };
}

/* ---------- допоміжне ---------- */
function sheet_(n) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(); let sh = ss.getSheetByName(n);
  if (!sh && SHEETS[n]) { ensureSchemaNow_(); sh = ss.getSheetByName(n); }
  return sh;
}
function rows_(n) {
  const v = sheet_(n).getDataRange().getValues(); const h = v.shift();
  return v.filter(r => r.join('') !== '').map(r => { const o = {}; h.forEach((k, i) => o[k] = r[i]); return o; });
}
function chal_(x) { const t = String(x || '').trim(); return !!t && !/^(ні|no|false|0)$/i.test(t); }
function curChallengeId_() { const ch = rows_('Челенджі').filter(r => isYes_(r['Активний'])).pop(); return ch ? String(ch['id']) : 'так'; }
function isYes_(x) { return x === true || /^(так|\+|1|yes|true)$/i.test(String(x).trim()); }
function iso_(d) { const x = new Date(d); return isNaN(x) ? String(d) : Utilities.formatDate(x, 'Europe/Kiev', 'yyyy-MM-dd'); }
function addDays(d, n) { const x = new Date(d); x.setDate(x.getDate() + n); return x; }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function img_(url) {
  url = String(url || '').trim(); if (!url) return '';
  const m = url.match(/\/d\/([\w-]{20,})/) || url.match(/[?&]id=([\w-]{20,})/);
  return m ? 'https://drive.google.com/thumbnail?id=' + m[1] + '&sz=w1400' : url;
}
function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}
function savePhoto_(dataUrl, name) {
  const m = String(dataUrl).match(/^data:(image\/[\w+.-]+);base64,(.+)$/);
  if (!m) return '';
  const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name + '_' + new Date().getTime() + '.jpg');
  const file = folder_().createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1400';
}
