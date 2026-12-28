/**
 * ХиП Бар — график, передача смены, общие банкеты, стоп-лист, общая чайная инвента и журнал «Кухня» (что взяли с кухни) и отчёт для шефа в виде отдельной Google-таблицы.
 * Вставить в Google-таблицу: Расширения → Apps Script → заменить всё → Сохранить.
 * Потом: Развернуть → Новое развертывание → Веб-приложение →
 *   «Выполнять от имени: Я», «У кого есть доступ: Все» → Развернуть → скопировать URL.
 * Листы («График», «Заметки», «Банкеты», «Кухня», «Стоп-лист», «Чайная инвента») создаются сами при первом обращении.
 * Если скрипт уже был развёрнут: заменить код, потом Развернуть → Управление развертываниями → ✎ → Версия: «Новая версия» → Развернуть.
 *   Адрес (URL) при этом остаётся прежним.
 */
var SH = {
  staff:   {name: 'График',  head: ['Дата', 'Люди (JSON)', 'Изменено']},
  notes:   {name: 'Заметки', head: ['ID', 'Дата', 'Автор', 'Текст', 'Время']},
  banquet: {name: 'Банкеты', head: ['ID', 'Дата', 'Название', 'Данные (JSON)', 'Изменено']},
  moves:   {name: 'Кухня',   head: ['ID', 'Дата', 'Кто', 'Позиция', 'Кол-во', 'Ед.', 'Комментарий', 'Время']},
  stop:    {name: 'Стоп-лист', head: ['ID', 'Тип', 'Позиция', 'Заметка', 'Кто добавил', 'Дата', 'Время', 'Дата снятия', 'Время снятия', 'Кто снял']},
  inv:     {name:'Чайная инвента', head:['Код', 'Позиция', 'Кто', 'Остаток', 'Когда вбили', 'Кто поправил', 'Ключ имени']}
};

function sheet_(k) {
  var ss = SpreadsheetApp.getActive(), c = SH[k], s = ss.getSheetByName(c.name);
  if (!s) {
    s = ss.insertSheet(c.name);
    s.getRange(1, 1, 1, c.head.length).setValues([c.head]).setFontWeight('bold');
    s.setFrozenRows(1);
    s.getRange(2, 1, s.getMaxRows() - 1, c.head.length).setNumberFormat('@'); // всё как текст: даты не превращаются в даты
  }
  return s;
}
function rows_(k) {
  var s = sheet_(k), n = s.getLastRow();
  if (n < 2) return [];
  var w = SH[k].head.length, tz = Session.getScriptTimeZone();
  return s.getRange(2, 1, n - 1, w).getValues().map(function (r) {
    return r.map(function (v) { return v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v); });
  });
}
function findRow_(k, col, val) { // номер строки листа или 0
  var s = sheet_(k), n = s.getLastRow();
  if (n < 2) return 0;
  var v = s.getRange(2, col, n - 1, 1).getValues();
  for (var i = 0; i < v.length; i++) {
    var x = v[i][0]; if (x instanceof Date) x = Utilities.formatDate(x, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    if (String(x) === String(val)) return i + 2;
  }
  return 0;
}
function put_(k, row, vals) {
  var s = sheet_(k), w = SH[k].head.length;
  if (!row) { row = s.getLastRow() + 1; s.getRange(row, 1, 1, w).setNumberFormat('@'); }
  s.getRange(row, 1, 1, w).setValues([vals]);
}
function now_() { return new Date().toISOString(); }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function names_(s) { try { var a = JSON.parse(s || '[]'); return Array.isArray(a) ? a : []; } catch (e) { return []; } }
function clip_(s, n) { return String(s == null ? '' : s).slice(0, n); }
var DATE_RE = /^\d{4}-\d{2}-\d{2}$/;

// ---------- чтение ----------
function doGet(e) {
  try {
    var p = (e && e.parameter) || {}, a = p.action || 'month';
    if (a === 'ping') return out_({ok: true, now: now_()});
    if (a === 'inv') return out_(invGet_());
    if (a === 'moves') { // записи «Кухни» за период + частые позиции для подсказок
      var mf = DATE_RE.test(p.from) ? p.from : '0000-00-00', mt = DATE_RE.test(p.to) ? p.to : '9999-99-99';
      var all = rows_('moves'), list = [], cnt = {};
      all.forEach(function (r) {
        var k = r[3] + '\u0001' + r[5]; cnt[k] = cnt[k] || {n: r[3], u: r[5], c: 0}; cnt[k].c++;
        if (r[1] >= mf && r[1] <= mt) list.push({id: r[0], date: r[1], who: r[2], item: r[3], qty: r[4], unit: r[5], note: r[6], ts: r[7]});
      });
      var items = Object.keys(cnt).map(function (k) { return cnt[k]; }).sort(function (x, y) { return y.c - x.c; }).slice(0, 80).map(function (o) { return {n: o.n, u: o.u}; });
      return out_({ok: true, now: now_(), moves: list, items: items});
    }
    if (a === 'stop') { // активные позиции и снятые за последние 14 дней (для сравнения «вчера / сегодня»)
      var today = DATE_RE.test(p.today) ? p.today : Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
      var lim = new Date(today + 'T12:00:00'); lim.setDate(lim.getDate() - 14);
      var limS = Utilities.formatDate(lim, Session.getScriptTimeZone(), 'yyyy-MM-dd'), st = [];
      rows_('stop').forEach(function (r) {
        if (!r[7] || r[7] >= limS) st.push({id: r[0], kind: r[1], name: r[2], note: r[3], who: r[4], date: r[5], ts: r[6], rdate: r[7], rts: r[8], rwho: r[9]});
      });
      return out_({ok: true, now: now_(), stop: st});
    }
    if (a === 'banquets') {
      return out_({ok: true, banquets: rows_('banquet').map(function (r) { return {id: r[0], date: r[1], title: r[2], data: r[3]}; })});
    }
    // month: график, заметки и банкеты за период from..to (включительно)
    var from = DATE_RE.test(p.from) ? p.from : '0000-00-00', to = DATE_RE.test(p.to) ? p.to : '9999-99-99';
    var staff = {}, notes = {}, bq = [];
    rows_('staff').forEach(function (r) { if (r[0] >= from && r[0] <= to) { var n = names_(r[1]); if (n.length) staff[r[0]] = n; } });
    rows_('notes').forEach(function (r) {
      if (r[1] >= from && r[1] <= to) (notes[r[1]] = notes[r[1]] || []).push({id: r[0], a: r[2], t: r[3], ts: r[4]});
    });
    rows_('banquet').forEach(function (r) { if (r[1] >= from && r[1] <= to) bq.push({id: r[0], date: r[1], title: r[2]}); });
    // известные имена — чтобы подсказывать их при добавлении в смену
    var known = {};
    rows_('staff').forEach(function (r) { names_(r[1]).forEach(function (n) { known[n] = (known[n] || 0) + 1; }); });
    var names = Object.keys(known).sort(function (x, y) { return known[y] - known[x]; }).slice(0, 40);
    return out_({ok: true, now: now_(), staff: staff, notes: notes, banquets: bq, names: names});
  } catch (err) { return out_({ok: false, error: String(err)}); }
}

// ---------- запись ----------
function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var b = JSON.parse((e && e.postData && e.postData.contents) || '{}'), a = b.action, res = {ok: true};
    if (a === 'staffAdd' || a === 'staffDel') {
      var d = String(b.date || ''), nm = clip_(b.name, 60).trim();
      if (!DATE_RE.test(d) || !nm) throw new Error('Нужны дата и имя');
      var row = findRow_('staff', 1, d), list = row ? names_(sheet_('staff').getRange(row, 2).getValue()) : [];
      if (a === 'staffAdd') { if (list.indexOf(nm) < 0) list.push(nm); }
      else list = list.filter(function (x) { return x !== nm; });
      put_('staff', row, [d, JSON.stringify(list), now_()]);
      res.names = list;
    } else if (a === 'noteAdd') {
      var nd = String(b.date || ''), id = clip_(b.id, 40), tx = clip_(b.text, 2000).trim();
      if (!DATE_RE.test(nd) || !id || !tx) throw new Error('Нужны дата и текст');
      if (!findRow_('notes', 1, id)) put_('notes', 0, [id, nd, clip_(b.author, 60), tx, clip_(b.ts, 40) || now_()]);
    } else if (a === 'noteDel') {
      var r1 = findRow_('notes', 1, clip_(b.id, 40)); if (r1) sheet_('notes').deleteRow(r1);
    } else if (a === 'bqSet') {
      var bid = clip_(b.id, 40), data = String(b.data || '');
      if (!bid || data.length > 45000) throw new Error('Банкет слишком большой или без id');
      put_('banquet', findRow_('banquet', 1, bid), [bid, clip_(b.date, 10), clip_(b.title, 200), data, now_()]);
    } else if (a === 'bqDel') {
      var r2 = findRow_('banquet', 1, clip_(b.id, 40)); if (r2) sheet_('banquet').deleteRow(r2);
    } else if (a === 'mvAdd') {
      var mid = clip_(b.id, 40), md = String(b.date || ''), it = clip_(b.item, 80).trim(), q = Number(String(b.qty).replace(',', '.')), un = clip_(b.unit, 12).trim();
      if (!mid || !DATE_RE.test(md) || !it || !(q > 0) || !un) throw new Error('Нужны дата, позиция, количество и единица');
      if (!findRow_('moves', 1, mid)) put_('moves', 0, [mid, md, clip_(b.who, 60), it, String(q), un, clip_(b.note, 300), clip_(b.ts, 40) || now_()]);
    } else if (a === 'mvDel') {
      var r3 = findRow_('moves', 1, clip_(b.id, 40)); if (r3) sheet_('moves').deleteRow(r3);
    } else if (a === 'mvReport') {
      res.url = report_(String(b.month || ''), String(b.upto || ''));
    } else if (a === 'stopAdd') {
      var sid = clip_(b.id, 40), sk = (b.kind === 'tea' ? 'tea' : (b.kind === 'bar' ? 'bar' : 'other')), sn = clip_(b.name, 100).trim(), sd = String(b.date || '');
      if (!sid || !sn || !DATE_RE.test(sd)) throw new Error('Нужны название и дата');
      var key = sn.toLowerCase().replace(/ё/g, 'е'), dup = false;
      rows_('stop').forEach(function (r) { if (!r[7] && r[1] === sk && r[2].toLowerCase().replace(/ё/g, 'е') === key) dup = true; });
      if (!dup && !findRow_('stop', 1, sid)) put_('stop', 0, [sid, sk, sn, clip_(b.note, 200), clip_(b.who, 60), sd, clip_(b.ts, 40) || now_(), '', '', '']);
    } else if (a === 'stopDel') {
      var rs = findRow_('stop', 1, clip_(b.id, 40)), dd = String(b.date || '');
      if (rs && DATE_RE.test(dd)) {
        var sh = sheet_('stop'); sh.getRange(rs, 8, 1, 3).setNumberFormat('@').setValues([[dd, clip_(b.ts, 40) || now_(), clip_(b.who, 60)]]);
      }
    } else if (a === 'invSet') {
      res = invSet_(b);
    } else if (a === 'invClear') {
      res = invClear_(b);
    } else if (a === 'schReport') {
      res.url = schedule_(String(b.month || ''));
    } else throw new Error('Неизвестное действие');
    return out_(res);
  } catch (err) {
    return out_({ok: false, error: String(err && err.message || err)});
  } finally { try { lock.releaseLock(); } catch (x) {} }
}


// ---------- общая чайная инвента ----------
// Одна строка = остаток одной позиции от одного человека. Заполняет любой, имя видно у каждой записи.
// Если 24 часа никто ничего не менял, начинается новая инвента; прежняя копируется на лист «Чайная инвента (прошлая)».
var INV_TTL = 24 * 60 * 60 * 1000;
function invSlug_(n) { return String(n || '').toLowerCase().replace(/ё/g, 'е').replace(/\|/g, ' ').replace(/\s+/g, ' ').trim(); }
function invClean_(s, n) { return String(s == null ? '' : s).replace(/[\u0000-\u001f|]/g, ' ').replace(/^[\s=+\-@]+/, '').replace(/\s+/g, ' ').trim().slice(0, n); }
function invProp_(k, v) {
  var p = PropertiesService.getScriptProperties();
  if (v === undefined) return p.getProperty(k) || '';
  p.setProperty(k, String(v));
}
function invRead_() { return rows_('inv').filter(function (r) { return r[0]; }); }
function invWrite_(rows) {
  var s = sheet_('inv'), w = SH.inv.head.length, max = s.getMaxRows(), last = s.getLastRow();
  if (rows.length + 1 > max) s.insertRowsAfter(max, rows.length + 1 - max);
  if (rows.length) s.getRange(2, 1, rows.length, w).setNumberFormat('@').setValues(rows);
  if (last > rows.length + 1) s.getRange(rows.length + 2, 1, last - rows.length - 1, w).clearContent();
}
function invArchive_(rows) {
  if (!rows.length) return;
  var ss = SpreadsheetApp.getActive(), name = 'Чайная инвента (прошлая)', w = SH.inv.head.length;
  var s = ss.getSheetByName(name) || ss.insertSheet(name);
  s.clear();
  var all = [SH.inv.head].concat(rows), max = s.getMaxRows();
  if (all.length > max) s.insertRowsAfter(max, all.length - max);
  s.getRange(1, 1, all.length, w).setNumberFormat('@').setValues(all);
}
function invRotate_(rows, now) {
  var last = Number(invProp_('invLast')) || 0;
  if (rows.length && last && now - last > INV_TTL) {
    invArchive_(rows); invWrite_([]);
    invProp_('invCleared', last + INV_TTL); invProp_('invClearedBy', '');
    return [];
  }
  return rows;
}
function invState_(rows, now) {
  return {ok: true, inv: 1, now: now, last: Number(invProp_('invLast')) || 0,
    cleared: Number(invProp_('invCleared')) || 0, clearedBy: invProp_('invClearedBy'),
    rows: rows.map(function (r) { return [r[0], r[6], r[2], r[3], r[5]]; })};
}
function invGet_() {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { var now = Date.now(); return invState_(invRotate_(invRead_(), now), now); }
  finally { lock.releaseLock(); }
}
// items: [{id, pos, who, x, age}] — who пустой = своя запись; иначе правка чужой; age = сколько мс назад вбили
function invSet_(b) {
  var me = invClean_(b.name, 30), mine = invSlug_(me);
  if (!mine) throw new Error('Нужно имя');
  var now = Date.now(), rows = invRotate_(invRead_(), now), cleared = Number(invProp_('invCleared')) || 0, changed = false;
  (b.items || []).slice(0, 400).forEach(function (it) {
    var id = String(it.id || ''), who = it.who ? invSlug_(it.who).slice(0, 30) : mine;
    if (!/^[\w-]{1,40}$/.test(id) || !who) return;
    var typed = now - Math.max(0, Number(it.age) || 0);
    if (typed < cleared) return; // вбито ещё в прошлую инвенту
    var i = -1;
    for (var k = 0; k < rows.length; k++) if (rows[k][0] === id && rows[k][6] === who) { i = k; break; }
    if (i > -1 && Date.parse(rows[i][4]) > typed + 2000) return; // эту запись уже меняли позже
    var x = String(it.x == null ? '' : it.x).replace(/[^0-9+\-.,\s]/g, '').trim().slice(0, 60), own = who === mine;
    if (!x) { if (i > -1) { rows.splice(i, 1); changed = true; } return; }
    if (i > -1) {
      rows[i][3] = x; rows[i][4] = new Date(typed).toISOString(); rows[i][5] = own ? '' : me;
      if (own) rows[i][2] = me;
      if (it.pos) rows[i][1] = invClean_(it.pos, 100);
    } else if (own) rows.push([id, invClean_(it.pos, 100), me, x, new Date(typed).toISOString(), '', who]);
    else return; // чужую запись уже убрали — не возвращаем
    changed = true;
  });
  if (changed) { invWrite_(rows); invProp_('invLast', now); }
  return invState_(rows, now);
}
function invClear_(b) {
  var now = Date.now();
  invArchive_(invRead_()); invWrite_([]);
  invProp_('invCleared', now); invProp_('invClearedBy', invClean_(b.name, 30)); invProp_('invLast', now);
  return invState_([], now);
}


// ---------- отчёт для шефа: отдельная красивая Google-таблица ----------
// Одна таблица на месяц: повторное нажатие обновляет ту же таблицу (её номер хранится в свойствах скрипта).
var MONTHS_ = ['январь', 'февраль', 'март', 'апрель', 'май', 'июнь', 'июль', 'август', 'сентябрь', 'октябрь', 'ноябрь', 'декабрь'];
function report_(month, upto) {
  if (!/^\d{4}-\d{2}$/.test(month)) throw new Error('Нужен месяц ГГГГ-ММ');
  var tz = Session.getScriptTimeZone(), items = {}, order = [], list = [];
  rows_('moves').forEach(function (r) {
    if (r[1].slice(0, 7) !== month) return;
    var q = Number(String(r[4]).replace(',', '.')); if (!(q > 0)) return;
    list.push({date: r[1], who: r[2], item: r[3], qty: q, unit: r[5], note: r[6]});
    var u = r[5], v = q;
    if (u === 'г') { u = 'кг'; v = q / 1000; } else if (u === 'мл') { u = 'л'; v = q / 1000; }
    var nm = String(r[3]).trim(), key = nm.toLowerCase().replace(/ё/g, 'е').replace(/\s+/g, ' ') + '|' + u;
    if (!items[key]) { items[key] = {name: nm.charAt(0).toUpperCase() + nm.slice(1), u: u, q: 0}; order.push(key); }
    items[key].q += v;
  });
  var tot = order.map(function (k) { return items[k]; }).sort(function (x, y) { return x.name.localeCompare(y.name, 'ru'); }).map(function (t) {
    if (t.u === 'кг' && t.q < 1) return {name: t.name, q: Math.round(t.q * 1000), u: 'г'};
    if (t.u === 'л' && t.q < 1) return {name: t.name, q: Math.round(t.q * 1000), u: 'мл'};
    return {name: t.name, q: Math.round(t.q * 1000) / 1000, u: t.u};
  });
  list.sort(function (x, y) { return x.date < y.date ? -1 : x.date > y.date ? 1 : 0; });
  var y = Number(month.slice(0, 4)), m = Number(month.slice(5, 7));
  var title = 'Кухня → бар, ' + MONTHS_[m - 1] + ' ' + y;
  var props = PropertiesService.getScriptProperties(), pk = 'rep:' + month, ss = null, id = props.getProperty(pk);
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) { ss = SpreadsheetApp.create(title); props.setProperty(pk, ss.getId()); }
  ss.rename(title);
  var s1 = ss.getSheets()[0], s2 = ss.getSheetByName('Записи');
  if (s1.getName() !== 'Итого') { var ex = ss.getSheetByName('Итого'); if (ex && ex.getSheetId() !== s1.getSheetId()) { s1 = ex; } else s1.setName('Итого'); }
  if (!s2) s2 = ss.insertSheet('Записи');
  [s1, s2].forEach(function (s) { s.clear(); s.clearFormats(); try { s.getBandings().forEach(function (b) { b.remove(); }); } catch (e) {} });
  var dk = '#3B3632', ac = '#D6A56D', ln = '#D9CFC4';
  // --- Итого ---
  var d = upto && /^\d{4}-\d{2}-\d{2}$/.test(upto) ? upto : Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  var dd = d.slice(8, 10) + '.' + d.slice(5, 7) + '.' + d.slice(0, 4);
  s1.getRange('A1').setValue(title).setFontSize(16).setFontWeight('bold').setFontColor(dk);
  s1.getRange('A2').setValue('Что бар взял с кухни за месяц. Данные на ' + dd).setFontColor('#7A7066');
  var hdr = s1.getRange(4, 1, 1, 3).setValues([['Позиция', 'Всего', 'Ед.']]);
  hdr.setBackground(dk).setFontColor('#F4ECDF').setFontWeight('bold').setVerticalAlignment('middle');
  s1.setRowHeight(4, 30);
  if (tot.length) {
    var body = s1.getRange(5, 1, tot.length, 3);
    body.setValues(tot.map(function (t) { return [t.name, t.q, t.u]; })).setVerticalAlignment('middle');
    s1.getRange(5, 2, tot.length, 1).setHorizontalAlignment('right').setFontWeight('bold');
    s1.getRange(5, 3, tot.length, 1).setFontColor('#7A7066');
    for (var i = 0; i < tot.length; i++) { s1.setRowHeight(5 + i, 28); if (i % 2) s1.getRange(5 + i, 1, 1, 3).setBackground('#F6F1EA'); }
    s1.getRange(4, 1, tot.length + 1, 3).setBorder(true, true, true, true, false, true, ln, SpreadsheetApp.BorderStyle.SOLID);
  } else {
    s1.getRange('A5').setValue('В этом месяце записей нет.').setFontColor('#7A7066');
  }
  s1.getRange(4, 2).setHorizontalAlignment('right');
  s1.setColumnWidth(1, 300); s1.setColumnWidth(2, 110); s1.setColumnWidth(3, 70);
  s1.setFrozenRows(4); s1.setHiddenGridlines(true);
  // --- Записи ---
  var h2 = s2.getRange(1, 1, 1, 6).setValues([['Дата', 'Кто взял', 'Позиция', 'Кол-во', 'Ед.', 'Комментарий']]);
  h2.setBackground(dk).setFontColor('#F4ECDF').setFontWeight('bold').setVerticalAlignment('middle');
  s2.setRowHeight(1, 30);
  if (list.length) {
    s2.getRange(2, 1, list.length, 1).setNumberFormat('@');
    s2.getRange(2, 1, list.length, 6).setValues(list.map(function (r) { return [r.date.slice(8, 10) + '.' + r.date.slice(5, 7) + '.' + r.date.slice(0, 4), r.who, r.item, r.qty, r.unit, r.note]; }));
    s2.getRange(2, 4, list.length, 1).setHorizontalAlignment('right');
    for (var j = 0; j < list.length; j++) if (j % 2) s2.getRange(2 + j, 1, 1, 6).setBackground('#F6F1EA');
    s2.getRange(1, 1, list.length + 1, 6).setBorder(true, true, true, true, false, true, ln, SpreadsheetApp.BorderStyle.SOLID);
  }
  [110, 120, 220, 80, 60, 260].forEach(function (w, k) { s2.setColumnWidth(k + 1, w); });
  s2.setFrozenRows(1); s2.setHiddenGridlines(true);
  s1.activate(); SpreadsheetApp.flush();
  return ss.getUrl();
}

// ---------- график смен месяца: отдельная аккуратная Google-таблица для менеджеров ----------
// Одна таблица на месяц: повторное нажатие обновляет её же.
var WD_ = ['вс', 'пн', 'вт', 'ср', 'чт', 'пт', 'сб'];
function colA_(n) { var s = ''; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
function schedule_(month) {
  if (!/^\d{4}-\d{2}$/.test(month)) throw new Error('Нужен месяц ГГГГ-ММ');
  var tz = Session.getScriptTimeZone(), y = Number(month.slice(0, 4)), m = Number(month.slice(5, 7)), n = new Date(y, m, 0).getDate();
  var day = {}, people = {}, bq = {};
  rows_('staff').forEach(function (r) {
    if (r[0].slice(0, 7) !== month) return;
    var d = Number(r[0].slice(8, 10)), list = names_(r[1]); if (!list.length) return;
    day[d] = list; list.forEach(function (x) { people[x] = (people[x] || 0) + 1; });
  });
  rows_('banquet').forEach(function (r) { if (r[1].slice(0, 7) === month) { var d = Number(r[1].slice(8, 10)); (bq[d] = bq[d] || []).push(r[2] || 'Банкет'); } });
  var names = Object.keys(people).sort(function (a, b) { return a.localeCompare(b, 'ru'); });
  var title = 'График смен, ' + MONTHS_[m - 1] + ' ' + y;
  var props = PropertiesService.getScriptProperties(), pk = 'sch:' + month, ss = null, id = props.getProperty(pk);
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) { ss = SpreadsheetApp.create(title); props.setProperty(pk, ss.getId()); }
  ss.rename(title);
  var s1 = ss.getSheetByName('График'), s2 = ss.getSheetByName('По дням');
  if (!s1) { s1 = ss.getSheets()[0]; s1.setName('График'); }
  if (!s2) s2 = ss.insertSheet('По дням');
  [s1, s2].forEach(function (s) { s.clear(); s.clearFormats(); });
  var dk = '#3B3632', ac = '#D6A56D', ln = '#D9CFC4', wk = '#EFE7DD', sh = '#F1D9B5', gr = '#7A7066';
  var today = new Date(), made = Utilities.formatDate(today, tz, 'dd.MM.yyyy');
  // --- лист «График» ---
  var C = n + 3, R0 = 5; // колонки: № | Сотрудник | дни | Смен
  s1.getRange('A1').setValue(title).setFontSize(16).setFontWeight('bold').setFontColor(dk);
  s1.getRange('A2').setValue('ХиП Бар · составлен ' + made + ' · С — смена, Б — банкет в этот день').setFontColor(gr);
  var head = ['№', 'Сотрудник'], wd = ['', ''];
  for (var d = 1; d <= n; d++) { head.push(d); wd.push(WD_[new Date(y, m - 1, d).getDay()]); }
  head.push('Смен'); wd.push('');
  s1.getRange(4, 1, 1, C).setValues([head]).setBackground(dk).setFontColor('#F4ECDF').setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
  s1.getRange(5, 1, 1, C).setValues([wd]).setBackground(dk).setFontColor('#CDBFAE').setFontSize(9).setHorizontalAlignment('center');
  for (var d2 = 1; d2 <= n; d2++) { var w = new Date(y, m - 1, d2).getDay(); if (w === 0 || w === 6) s1.getRange(5, 2 + d2).setFontColor('#EDB48F'); }
  s1.setRowHeight(4, 26);
  var first = R0 + 1, rowsN = Math.max(names.length, 1);
  var grid = [];
  if (names.length) {
    names.forEach(function (nm, i) {
      var row = [i + 1, nm];
      for (var d3 = 1; d3 <= n; d3++) row.push(day[d3] && day[d3].indexOf(nm) > -1 ? 'С' : '');
      row.push(''); grid.push(row);
    });
    s1.getRange(first, 1, names.length, C).setValues(grid).setVerticalAlignment('middle').setHorizontalAlignment('center');
    s1.getRange(first, 2, names.length, 1).setHorizontalAlignment('left').setFontWeight('bold');
    for (var i2 = 0; i2 < names.length; i2++) s1.getRange(first + i2, C).setFormula('=COUNTIF(C' + (first + i2) + ':' + colA_(n + 2) + (first + i2) + ',"С")');
    s1.getRange(first, C, names.length, 1).setFontWeight('bold');
  } else {
    s1.getRange(first, 2).setValue('В этом месяце смен пока не внесено').setFontColor(gr);
  }
  // выходные и смены
  for (var d4 = 1; d4 <= n; d4++) {
    var w4 = new Date(y, m - 1, d4).getDay();
    if (w4 === 0 || w4 === 6) s1.getRange(first, 2 + d4, rowsN, 1).setBackground(wk);
  }
  names.forEach(function (nm, i) { for (var d5 = 1; d5 <= n; d5++) if (day[d5] && day[d5].indexOf(nm) > -1) s1.getRange(first + i, 2 + d5).setBackground(sh).setFontWeight('bold').setFontColor(dk); });
  // итоги по дням и банкеты
  var tr = first + rowsN, br = tr + 1;
  var tot = ['', 'На смене, человек'], bqr = ['', 'Банкеты'];
  for (var d6 = 1; d6 <= n; d6++) { tot.push(day[d6] ? day[d6].length : ''); bqr.push(bq[d6] ? 'Б' : ''); }
  tot.push(''); bqr.push('');
  s1.getRange(tr, 1, 2, C).setValues([tot, bqr]).setHorizontalAlignment('center').setFontColor(dk);
  s1.getRange(tr, 2, 2, 1).setHorizontalAlignment('left').setFontWeight('bold');
  s1.getRange(tr, 1, 2, C).setBackground('#F6F1EA');
  s1.getRange(4, 1, rowsN + 4, C).setBorder(true, true, true, true, true, true, ln, SpreadsheetApp.BorderStyle.SOLID);
  s1.setColumnWidth(1, 34); s1.setColumnWidth(2, 170);
  for (var c = 3; c <= n + 2; c++) s1.setColumnWidth(c, 30);
  s1.setColumnWidth(C, 60);
  // список банкетов под таблицей
  var lr = br + 2, bl = [];
  Object.keys(bq).map(Number).sort(function (a, b) { return a - b; }).forEach(function (d7) { bq[d7].forEach(function (t) { bl.push([('0' + d7).slice(-2) + '.' + month.slice(5, 7), t]); }); });
  if (bl.length) {
    s1.getRange(lr, 2).setValue('Банкеты месяца').setFontWeight('bold').setFontColor(dk);
    s1.getRange(lr + 1, 2, bl.length, 2).setValues(bl).setHorizontalAlignment('left');
    for (var k = 0; k < bl.length; k++) s1.getRange(lr + 1 + k, 3, 1, 1).setFontColor(dk);
  }
  s1.setFrozenRows(5); s1.setFrozenColumns(2); s1.setHiddenGridlines(true);
  // --- лист «По дням» ---
  s2.getRange(1, 1, 1, 4).setValues([['Дата', 'День', 'На смене', 'Банкеты']]).setBackground(dk).setFontColor('#F4ECDF').setFontWeight('bold').setVerticalAlignment('middle');
  s2.setRowHeight(1, 28);
  var WDF = ['воскресенье', 'понедельник', 'вторник', 'среда', 'четверг', 'пятница', 'суббота'], rows = [];
  for (var d8 = 1; d8 <= n; d8++) rows.push([('0' + d8).slice(-2) + '.' + month.slice(5, 7) + '.' + y, WDF[new Date(y, m - 1, d8).getDay()], day[d8] ? day[d8].join(', ') : '—', bq[d8] ? bq[d8].join(', ') : '']);
  s2.getRange(2, 1, n, 1).setNumberFormat('@');
  s2.getRange(2, 1, n, 4).setValues(rows).setVerticalAlignment('middle').setWrap(true);
  for (var d9 = 1; d9 <= n; d9++) { var w9 = new Date(y, m - 1, d9).getDay(); if (w9 === 0 || w9 === 6) s2.getRange(1 + d9, 1, 1, 4).setBackground(wk); if (!day[d9]) s2.getRange(1 + d9, 3).setFontColor(gr); }
  s2.getRange(1, 1, n + 1, 4).setBorder(true, true, true, true, true, true, ln, SpreadsheetApp.BorderStyle.SOLID);
  [100, 120, 320, 240].forEach(function (wd2, k2) { s2.setColumnWidth(k2 + 1, wd2); });
  s2.setFrozenRows(1); s2.setHiddenGridlines(true);
  s1.activate(); SpreadsheetApp.flush();
  return ss.getUrl();
}

/** По желанию: выполнить один раз вручную, чтобы сразу создать листы и выдать разрешения. */
function setup() { sheet_('staff'); sheet_('notes'); sheet_('banquet'); sheet_('moves'); sheet_('inv'); }
