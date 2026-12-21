/**
 * Зачётная ведомость в Excel (кнопка «Ведомость в Excel» у преподавателя).
 * Процент студента = тот же итог, что в журнале: сумма(вес × оценка работы) / сумма весов группы
 * (несданная работа = 0, посещаемость входит, если у неё есть вес).
 * Файл собирается в браузере (ExcelJS + VedomostJs.html), сервер отдаёт только список.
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
  var ro = [];
  try { ro = _progressRows(group).map(function (p) { return p.ro; }); } catch (e) {}
  return {group: group, students: students, ro: ro};
}
