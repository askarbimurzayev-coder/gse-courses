/* Зачётная ведомость в Excel (.xlsx) по образцу колледжа.
 *
 * Работает в браузере (нужен ExcelJS: https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js)
 * и в Node (require('exceljs')).
 *
 *   const buf = await Vedomost.build(meta, students);   // ArrayBuffer/Buffer с .xlsx
 *   await Vedomost.download(meta, students);            // в браузере: скачать файл
 *
 * meta: {
 *   number,       // номер ведомости (необязательно, иначе «№__________»)
 *   semester,     // 4
 *   course,       // 2
 *   group,        // 'АиУ 1-24'
 *   discipline,   // 'ПМ 01-… / РО 1.6 …'
 *   specialty,    // '07140100 - Автоматизация и управление технологическими процессами'
 *   teacher,      // ФИО преподавателя
 *   date,         // Date или 'ГГГГ-ММ-ДД'
 *   deputy,       // ФИО заместителя директора по УР
 *   sheetName     // имя листа (необязательно)
 * }
 * students: [{ name: 'Фамилия Имя Отчество', percent: 0..100 | null }]
 *   percent = null/'' → «н/а» (не аттестован).
 *
 * Оценки считаются формулами Excel, как в образце; значения также сохранены в файле,
 * поэтому они видны и в просмотрщиках, которые формулы не пересчитывают.
 */
(function (root) {
  'use strict';

  // Шкала: нижняя граница процента → [цифровая, буквенная]
  const SCALE = [
    [95, 4, 'A'], [90, 3.67, 'A-'], [85, 3.33, 'B+'], [80, 3, 'B'], [75, 2.67, 'B-'],
    [70, 2.33, 'C+'], [65, 2, 'C'], [60, 1.67, 'C-'], [55, 1.33, 'D+'], [50, 1, 'D'], [0, 0, 'F'],
  ];
  const NA = 'н/а';

  function grade(p) {
    if (p == null || p === '' || isNaN(+p)) return { num: NA, letter: NA };
    for (const [min, num, letter] of SCALE) if (+p >= min) return { num, letter };
    return { num: 0, letter: 'F' };
  }

  // Вложенные IF по шкале: от меньшего к большему, как в образце
  function scaleFormula(cell, pick) {
    const asc = SCALE.slice().reverse(); // F(0) … A(95)
    let f = pick(asc[asc.length - 1]);
    for (let i = asc.length - 2; i >= 0; i--) f = `IF(${cell}<${asc[i + 1][0]},${pick(asc[i])},${f})`;
    return `IF(ISNUMBER(${cell}),${f},"${NA}")`;
  }

  function toDate(d) {
    if (!d) return null;
    if (d instanceof Date) return d;
    const m = String(d).match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (m) return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
    const r = String(d).match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})/);
    if (r) return new Date(Date.UTC(+r[3], +r[2] - 1, +r[1]));
    return String(d);
  }

  function getExcelJS() {
    if (root.ExcelJS) return root.ExcelJS;
    if (typeof require === 'function') return require('exceljs');
    throw new Error('ExcelJS не загружен');
  }

  async function build(meta, students) {
    const ExcelJS = getExcelJS();
    meta = meta || {};
    students = (students || []).filter(s => s && String(s.name || '').trim());
    // Процент в ведомости целый; оценка считается от того же округлённого числа, что стоит в ячейке
    students = students.map(s => {
      const ok = !(s.percent == null || s.percent === '' || isNaN(+s.percent));
      return Object.assign({}, s, { percent: ok ? Math.round(+s.percent) : null });
    });

    const wb = new ExcelJS.Workbook();
    wb.creator = 'GSE';
    const title = (meta.sheetName || 'Ведомость').replace(/[\\/*?:[\]]/g, ' ').slice(0, 31);
    const ws = wb.addWorksheet(title, {
      pageSetup: {
        paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 1,
        margins: { left: 0.71, right: 0.71, top: 0.75, bottom: 0.75, header: 0.31, footer: 0.31 },
      },
    });

    const TNR = { name: 'Times New Roman', size: 11 };
    // Сколько строк займёт текст при переносе по словам в ячейке D:H (≈58 знаков в строке при шрифте 11)
    const lines = (t, per) => String(t || '').split(/\s+/).reduce((a, w) => {
      if (!w) return a;
      if (a.cur && a.cur + 1 + w.length > per) { a.n++; a.cur = w.length; } else a.cur += (a.cur ? 1 : 0) + w.length;
      return a;
    }, { n: 1, cur: 0 }).n;
    const rowH = t => Math.max(15.75, 15 * lines(t, 58) + 2);
    const thin = { style: 'thin' };
    const box = { top: thin, left: thin, bottom: thin, right: thin };
    ws.columns = [
      { width: 7 }, { width: 15 }, { width: 11 }, { width: 11 },
      { width: 14 }, { width: 11 }, { width: 11 }, { width: 16 },
    ];

    const put = (addr, value, opt) => {
      const c = ws.getCell(addr);
      c.value = value;
      c.font = Object.assign({}, TNR, opt && opt.font);
      c.alignment = Object.assign({ vertical: 'middle', wrapText: true }, opt && opt.align);
      if (opt && opt.border) c.border = box;
      if (opt && opt.fmt) c.numFmt = opt.fmt;
      return c;
    };
    const merge = (range, addr, value, opt) => { ws.mergeCells(range); return put(addr, value, opt); };
    const center = { align: { horizontal: 'center' } };
    const left = { align: { horizontal: 'left' } };

    // Шапка
    ws.getRow(2).height = 48;
    merge('B2:D2', 'B2', '«Apec PetroTechnic жоғары колледжі» ЖШС', center);
    merge('E2:G2', 'E2', 'ТОО «Высший Колледж Apec Petrotechnic»', center);
    merge('B4:D4', 'B4', 'СЫНАҚ ВЕДОМОСІ', center);
    merge('E4:G4', 'E4', 'ЗАЧЕТНАЯ ВЕДОМОСТЬ', center);

    put('B6', meta.number ? '№ ' + meta.number : '№__________', left);
    put('D6', 'Семестр:', left); put('E6', meta.semester ?? '', center);
    put('D7', 'Курс:', left); put('E7', meta.course ?? '', center);
    put('D8', 'Группа:', left); put('E8', meta.group ?? '', center);

    const disc = String(meta.discipline || '');
    ws.getRow(10).height = Math.max(31.5, rowH(disc));
    ws.getRow(11).height = rowH(meta.specialty);
    merge('B10:C10', 'B10', 'Наименование дисциплины', left);
    merge('D10:H10', 'D10', disc, left);
    merge('B11:C11', 'B11', 'Специальность', left);
    merge('D11:H11', 'D11', meta.specialty || '', left);
    merge('B12:C12', 'B12', 'Преподаватель', left);
    merge('D12:H12', 'D12', meta.teacher || '', left);
    merge('B13:C13', 'B13', 'Дата проведения зачета', left);
    merge('D13:H13', 'D13', toDate(meta.date) || '', Object.assign({ fmt: 'dd.mm.yyyy' }, left));

    // Таблица
    const head = { font: { bold: true }, align: { horizontal: 'center' }, border: true };
    merge('A15:A16', 'A15', '№ п/п', head);
    merge('B15:D16', 'B15', 'Ф.И.О. студента', head);
    merge('E15:G15', 'E15', 'Оценка', head);
    merge('H15:H16', 'H15', 'Подпись преподавателя', head);
    put('E16', 'в процентах', head); put('F16', 'цифровой', head); put('G16', 'буквенная', head);
    ws.getRow(15).height = 18; ws.getRow(16).height = 31.5;
    ['C15', 'D15', 'F15', 'G15', 'C16', 'D16', 'A16', 'B16', 'H16'].forEach(a => { ws.getCell(a).border = box; });

    const first = 17;
    students.forEach((s, i) => {
      const r = first + i, g = grade(s.percent);
      const has = !(s.percent == null || s.percent === '' || isNaN(+s.percent));
      ws.getRow(r).height = 15.6;
      put('A' + r, i + 1, { align: { horizontal: 'center' }, border: true });
      merge(`B${r}:D${r}`, 'B' + r, String(s.name).trim(), { align: { horizontal: 'left' }, border: true });
      ['C', 'D'].forEach(c => { ws.getCell(c + r).border = box; });
      put('E' + r, has ? Math.round(+s.percent) : NA, { align: { horizontal: 'center' }, border: true });
      put('F' + r, { formula: scaleFormula('E' + r, x => x[1]), result: g.num },
        { align: { horizontal: 'center' }, border: true });
      put('G' + r, { formula: scaleFormula('E' + r, x => `"${x[2]}"`), result: g.letter },
        { align: { horizontal: 'center' }, border: true });
      put('H' + r, '', { border: true });
    });
    const last = first + Math.max(students.length, 1) - 1;
    const G = `G${first}:G${last}`;

    // Подсчёты (как скрытый блок в образце, ниже области печати)
    const cnt = { a: 0, b: 0, c: 0, f: 0, na: 0 };
    students.forEach(s => {
      const l = grade(s.percent).letter;
      if (l === 'A' || l === 'A-') cnt.a++;
      else if (['B+', 'B', 'B-', 'C+'].includes(l)) cnt.b++;
      else if (['C', 'C-', 'D+', 'D'].includes(l)) cnt.c++;
      else if (l === 'F') cnt.f++;
      else cnt.na++;
    });
    const n = students.length || 1;
    const S = last + 14; // начало служебного блока
    const cn = r => `G${S + r}`;
    const svc = [
      ['Кол-во уч-ся', { formula: `${cn(6)}`, result: students.length }],
      ['Кол-во A A-', { formula: `COUNTIF(${G},"A")+COUNTIF(${G},"A-")`, result: cnt.a }],
      ['Кол-во B C', { formula: `COUNTIF(${G},"B+")+COUNTIF(${G},"B")+COUNTIF(${G},"B-")+COUNTIF(${G},"C+")`, result: cnt.b }],
      ['Кол-во C D', { formula: `COUNTIF(${G},"C")+COUNTIF(${G},"C-")+COUNTIF(${G},"D+")+COUNTIF(${G},"D")`, result: cnt.c }],
      ['Кол-во F', { formula: `COUNTIF(${G},"F")`, result: cnt.f }],
      ['Кол-во н/а', { formula: `COUNTIF(${G},"${NA}")`, result: cnt.na }],
      ['ПРОВЕРКА КОЛ-ВА', { formula: `SUM(${cn(1)}:${cn(5)})`, result: students.length }],
      ['Успеваемость', { formula: `IFERROR((${cn(1)}+${cn(2)}+${cn(3)})/${cn(0)},0)`, result: (cnt.a + cnt.b + cnt.c) / n }, '0.00%'],
      ['Качество знаний', { formula: `IFERROR((${cn(1)}+${cn(2)})/${cn(0)},0)`, result: (cnt.a + cnt.b) / n }, '0.00%'],
      ['Степень обученн', { formula: `IFERROR((${cn(1)}+${cn(2)}*0.64+${cn(3)}*0.36+${cn(4)}*0.16+${cn(5)}*0.08)/${cn(0)},0)`,
        result: (cnt.a + cnt.b * 0.64 + cnt.c * 0.36 + cnt.f * 0.16 + cnt.na * 0.08) / n }, '0.00%'],
      ['Средний балл', { formula: `IFERROR((${cn(1)}*5+${cn(2)}*4+${cn(3)}*3+${cn(4)}*2)/${cn(0)},0)`,
        result: (cnt.a * 5 + cnt.b * 4 + cnt.c * 3 + cnt.f * 2) / n }, '0.00'],
    ];
    svc.forEach(([label, v, fmt], i) => {
      const r = S + i, small = { name: 'Calibri', size: 11, color: { argb: 'FF808080' } };
      const a = ws.getCell('F' + r); a.value = label; a.font = small;
      const b = ws.getCell('G' + r); b.value = v; b.font = small; if (fmt) b.numFmt = fmt;
      ws.getRow(r).hidden = true;
    });

    // Итоги под таблицей
    const R = last + 2;
    const sumRows = [
      ['Успеваемость - ', cn(7), 'A , A-', cn(1), '0.00%'],
      ['Качество знаний -', cn(8), 'B+ , B , B- , C+', cn(2), '0.00%'],
      ['Степень обученности -', cn(9), 'C , C- , D+ , D', cn(3), '0.00%'],
      ['Средний балл - ', cn(10), 'F', cn(4), '0.00'],
    ];
    const small = { name: 'Times New Roman', size: 11 };
    sumRows.forEach(([lbl, ref, grp, cref, fmt], i) => {
      const r = R + i, res = svc[7 + i][1].result, cres = svc[1 + i][1].result;
      ws.mergeCells(`A${r}:B${r}`);
      const a = ws.getCell('A' + r); a.value = lbl; a.font = small; a.border = box;
      ws.getCell('B' + r).border = box;
      const c = ws.getCell('C' + r); c.value = { formula: ref, result: res }; c.numFmt = fmt;
      c.font = small; c.border = box; c.alignment = { horizontal: 'center' };
      const e = ws.getCell('E' + r); e.value = grp; e.font = small; e.border = box;
      const f = ws.getCell('F' + r); f.value = { formula: cref, result: cres }; f.font = small; f.border = box;
      f.alignment = { horizontal: 'center' };
    });

    // Подписи
    const P = R + 5;
    merge(`A${P}:D${P}`, 'A' + P, 'Подпись преподавателя______________', left);
    merge(`E${P}:G${P}`, 'E' + P, '__________________________', center);
    merge(`E${P + 1}:G${P + 1}`, 'E' + (P + 1), '(Ф.И.О. преподавателя)', { align: { horizontal: 'center', vertical: 'top' }, font: { size: 10 } });
    merge(`A${P + 3}:D${P + 3}`, 'A' + (P + 3), 'Заместитель директора по УР', left);
    merge(`E${P + 3}:G${P + 3}`, 'E' + (P + 3), meta.deputy || '', center);

    // Подпись (картинка PNG с прозрачным фоном): meta.signature = {base64, w, h}; meta.signRows — ещё и в каждой строке
    const sig = meta.signature;
    if (sig && sig.base64 && sig.w && sig.h) {
      const id = wb.addImage({ base64: sig.base64, extension: 'png' });
      const fit = (maxW, maxH) => { const k = Math.min(maxW / sig.w, maxH / sig.h); return { width: Math.round(sig.w * k), height: Math.round(sig.h * k) }; };
      ws.addImage(id, { tl: { col: 2.3, row: P - 1.75 }, ext: fit(140, 48), editAs: 'oneCell' });
      if (meta.signRows) students.forEach((s, i) => {
        const e = fit(100, 19);
        ws.addImage(id, { tl: { col: 7 + Math.max(0.03, 0.5 - e.width / 2 / 117), row: first + i - 1 + 0.05 }, ext: e, editAs: 'oneCell' });
      });
    }

    ws.pageSetup.printArea = `A1:H${P + 3}`;
    return wb.xlsx.writeBuffer();
  }

  function fileName(meta) {
    const clean = s => String(s || '').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, '_').replace(/^_|_$/g, '');
    const ro = (String(meta.discipline || '').match(/РО\s*[\d.]+/) || [''])[0];
    return ['Зачетная_ведомость', clean(meta.group), clean(ro)].filter(Boolean).join('_') + '.xlsx';
  }

  async function download(meta, students, name) {
    const buf = await build(meta, students);
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = name || fileName(meta || {});
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 2000);
  }

  const api = { build, download, grade, fileName, SCALE };
  if (typeof module === 'object' && module.exports) module.exports = api;
  root.Vedomost = api;
})(typeof window !== 'undefined' ? window : globalThis);
