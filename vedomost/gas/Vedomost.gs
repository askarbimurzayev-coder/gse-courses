/**
 * Зачётная ведомость в Excel (кнопка «Ведомость в Excel» у преподавателя).
 * Процент студента = тот же итог, что в журнале: сумма(вес × оценка работы) / сумма весов группы
 * (несданная работа = 0, посещаемость входит, если у неё есть вес).
 * Шапка (РО, модуль, курс, семестр, преподаватель, дата) подсказывается из таблицы «Учёт часов»
 * (та же, что для расписания: свойство SCHEDULE_SS_ID), листы «План», «Темы», «Журнал».
 * Файл собирается в браузере (ExcelJS + VedomostJs.html), сервер отдаёт только данные.
 */
function api_vedomost(token, group) {
  _teacher(token);
  group = String(group || '').trim();
  if (!group) throw new Error('Выберите группу вверху');
  var byseed = {};
  _table('Marks').rows.forEach(function (r) { (byseed[r.Seed] = byseed[r.Seed] || {})[r.WorkKey] = r; });
  var w = _weightsFor(group), actx = _attCtx();
  var students = _table('Students').rows
    .filter(function (r) { return r.Role !== 'teacher' && String(r.Group) === group && String(r.FIO || '').trim(); })
    .sort(function (a, b) { return String(a.FIO).localeCompare(String(b.FIO), 'ru'); })
    .map(function (r) {
      var t = r.Seed ? _grandTotal(byseed[r.Seed] || {}, w, actx.pct(r.Seed, group)) : null;
      return {name: String(r.FIO).trim(), percent: t};
    });
  var plan = [], planErr = '';
  try { plan = _vedPlan(group); } catch (e) { planErr = String(e.message || e); }
  return {group: group, students: students, plan: plan, planErr: planErr};
}

// РО группы из «Учёт часов»: [{ro, module, title, course, semester, teacher, lastDate}]
// Название РО без служебных хвостов из РУП: «… || Всего часов за РО 3.1 Определять …» → «РО 3.1 Определять …»
function _vedTitle(s) {
  s = String(s || '');
  var m = s.match(/Всего часов за\s*(.+)$/i); if (m) s = m[1];
  s = s.split('||')[0].replace(/(\d)\.\s+(\d)/g, '$1.$2').replace(/\s+/g, ' ');
  return s.replace(/\.{3}$/, '').trim();
}

function _vedPlan(group) {
  var id = PropertiesService.getScriptProperties().getProperty('SCHEDULE_SS_ID');
  if (!id) return [];
  var ss = SpreadsheetApp.openById(id), gk = _gkey(group), excl = _exclMap();
  var rows = function (name) {
    var sh = ss.getSheetByName(name); if (!sh || sh.getLastRow() < 2) return null;
    var v = sh.getDataRange().getDisplayValues(), H = {};
    v[0].forEach(function (n, i) { H[String(n).trim()] = i; });
    return {H: H, v: v.slice(1)};
  };
  var cell = function (t, r, name) { var i = t.H[name]; return i === undefined ? '' : String(r[i] == null ? '' : r[i]).trim(); };

  // Полные названия РО из «Темы»: по файлу РУП и РО, запасной вариант — только по РО
  var titles = {}, titlesRo = {}, T = rows('Темы');
  if (T) T.v.forEach(function (r) {
    var ro = _roKey(cell(T, r, 'РО')), name = _vedTitle(cell(T, r, 'Название РО в РУП')), file = cell(T, r, 'Файл РУП');
    if (!ro || !name) return;
    if (!titles[file + '|' + ro]) titles[file + '|' + ro] = name;
    if (!titlesRo[ro]) titlesRo[ro] = name;
  });

  // «Журнал»: курс, преподаватель, последняя проведённая пара, полное название РО по каждому РО группы
  var jr = {}, J = rows('Журнал');
  if (J) J.v.forEach(function (r) {
    if (_gkey(cell(J, r, 'Группа')) !== gk) return;
    var ro = _roKey(cell(J, r, 'РО')); if (!ro) return;
    var x = jr[ro] || (jr[ro] = {course: '', teacher: '', last: '', lastT: 0, full: ''});
    var c = cell(J, r, 'Источник').match(/(\d)\s*курс/); if (c && !x.course) x.course = +c[1];
    var t = cell(J, r, 'Преподаватель (как в расписании)'); if (t && !x.teacher) x.teacher = t;
    var f = cell(J, r, 'Тема (РО полностью)').replace(/\.{3}$/, '').trim(); if (f && f.length > x.full.length) x.full = f;
    var st = cell(J, r, 'Статус'), d = cell(J, r, 'Дата').match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})$/);
    if (d && (st === 'проведено' || st === 'замена')) {
      var ms = new Date(+d[3], +d[2] - 1, +d[1]).getTime();
      if (ms > x.lastT) { x.lastT = ms; x.last = d[3] + '-' + ('0' + d[2]).slice(-2) + '-' + ('0' + d[1]).slice(-2); }
    }
  });

  var out = [], seen = {}, P = rows('План');
  if (P) P.v.forEach(function (r) {
    if (_gkey(cell(P, r, 'Группа')) !== gk) return;
    var roText = cell(P, r, 'РО'), ro = _roKey(roText);
    if (!ro || seen[ro] || _isExcl(excl, group, roText)) return;
    seen[ro] = 1;
    var j = jr[ro] || {}, file = cell(P, r, 'Файл РУП');
    var title = titles[file + '|' + ro] || titlesRo[ro] || _vedTitle(j.full) || roText;
    var sem = Number(cell(P, r, 'Сем.')) || 0, course = j.course || '';
    out.push({ro: roText, module: cell(P, r, 'Модуль'), title: title, course: course,
              semester: course && sem ? (course - 1) * 2 + sem : '', teacher: j.teacher || '', lastDate: j.last || ''});
  });
  return out;
}
