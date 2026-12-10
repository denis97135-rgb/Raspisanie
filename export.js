/*
 * export.js — собирает xlsx.
 *  • для преподавателя: лист «Расписание» (дни — строки, пары — колонки, как в исходном файле) + лист «Список»;
 *  • для группы: по листу на группу, в ячейках предмет, кабинет и преподаватель.
 * Цвета заливки из исходного файла переносятся как есть.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.ScheduleExport = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const BORDER = { style: 'thin', color: { argb: 'FFBFBFBF' } };
  const BORDERS = { top: BORDER, left: BORDER, bottom: BORDER, right: BORDER };
  const HEAD_FILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F3A5F' } };
  const solid = (rgb) => ({ type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + rgb } });
  const GREY = { argb: 'FF666666' };

  const slotLabel = (l) => (l.from === l.to ? String(l.from) : l.from + '–' + l.to);
  const shiftTitle = (no, time) => (no === 1 ? '1 смена\nс ' + time : no === 2 ? '2 смена\nс ' + time : 'смена не указана');
  const PAIR_W = 30;

  function estimateLines(text, width) {
    return text.split('\n').reduce((n, line) => n + Math.max(1, Math.ceil(line.length / Math.max(8, width * 0.95))), 0);
  }

  // Раскладываем пары по подстрокам: пересекающиеся по времени — в разные строки
  function packRows(list) {
    const rows = [];
    list.slice().sort((a, b) => a.from - b.from || a.to - b.to).forEach((l) => {
      const row = rows.find((r) => r.every((x) => x.to < l.from || x.from > l.to));
      if (row) row.push(l); else rows.push([l]);
    });
    return rows;
  }

  // Содержимое ячейки: rich-текст и обычный текст (для оценки высоты)
  function cellContent(l, kind) {
    const rich = [], plain = [];
    const add = (text, font) => { rich.push(font ? { text, font } : { text }); plain.push(text); };
    if (kind === 'teacher') {
      add(l.groups.join(' + '), { bold: true, size: 12 });
      add('\n' + l.subject);
      if (l.room) add('\nкаб. ' + l.room, { bold: true });
    } else {
      add(l.subject, { bold: true });
      if (l.room) add('\nкаб. ' + l.room, { bold: true });
      const t = l.teacher || (/^ПП/i.test(l.subject) ? 'практика' : '');
      if (t) add('\n' + t, { italic: true, color: GREY });
    }
    return { rich, plain: plain.join('') };
  }

  /** Таблица «дни — строки, пары — колонки». Возвращает следующую свободную строку. */
  function writeTimetable(ws, analysis, lessons, kind, top) {
    const maxSlot = Math.max(4, ...lessons.map((l) => l.to));
    ws.getColumn(1).width = 18;
    ws.getColumn(2).width = 11;
    for (let i = 0; i < maxSlot; i++) ws.getColumn(3 + i).width = PAIR_W;

    const heads = ['День', 'Смена'];
    for (let i = 1; i <= maxSlot; i++) heads.push(i + ' пара');
    heads.forEach((h, i) => {
      const c = ws.getCell(top, i + 1);
      c.value = h;
      c.fill = HEAD_FILL;
      c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      c.alignment = { horizontal: 'center', vertical: 'middle' };
      c.border = BORDERS;
    });
    ws.getRow(top).height = 24;

    let r = top + 1;
    analysis.days.forEach((d) => {
      const dayLessons = lessons.filter((l) => l.dow === d.dow);
      const dayStart = r;
      const dayCell = ws.getCell(r, 1);
      dayCell.value = d.name + (d.date ? '\n' + d.date : '');

      if (!dayLessons.length) {
        const c = ws.getCell(r, 3);
        c.value = 'нет пар';
        ws.mergeCells(r, 3, r, 2 + maxSlot);
        c.font = { italic: true, color: GREY };
        c.alignment = { horizontal: 'center', vertical: 'middle' };
        for (let k = 2; k <= 2 + maxSlot; k++) ws.getCell(r, k).border = BORDERS;
        ws.getRow(r).height = 28;
        r++;
      } else {
        const nos = [...new Set(dayLessons.map((l) => l.shiftNo))].sort((a, b) => a - b);
        nos.forEach((no) => {
          const inShift = dayLessons.filter((l) => l.shiftNo === no);
          const time = (inShift.find((l) => l.shift) || {}).shift || '';
          const rows = packRows(inShift);
          const shiftStart = r;
          rows.forEach((row) => {
            for (let k = 3; k < 3 + maxSlot; k++) ws.getCell(r, k).border = BORDERS;
            let h = 30;
            row.forEach((l) => {
              const c1 = 2 + l.from, c2 = 2 + l.to;
              const cell = ws.getCell(r, c1);
              const { rich, plain } = cellContent(l, kind);
              cell.value = { richText: rich };
              cell.alignment = { vertical: 'top', wrapText: true };
              if (c2 > c1) ws.mergeCells(r, c1, r, c2);
              for (let k = c1; k <= c2; k++) {
                ws.getCell(r, k).border = BORDERS;
                if (l.fill) ws.getCell(r, k).fill = solid(l.fill);
              }
              h = Math.max(h, estimateLines(plain, PAIR_W * (c2 - c1 + 1)) * 15 + 8);
            });
            ws.getRow(r).height = Math.min(409, h);
            r++;
          });
          const sc = ws.getCell(shiftStart, 2);
          sc.value = shiftTitle(no, time);
          if (r - 1 > shiftStart) ws.mergeCells(shiftStart, 2, r - 1, 2);
          for (let k = shiftStart; k < r; k++) {
            ws.getCell(k, 2).border = BORDERS;
            ws.getCell(k, 2).fill = solid('F2F2F2');
          }
          sc.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
          sc.font = { size: 10 };
        });
      }
      if (r - 1 > dayStart) ws.mergeCells(dayStart, 1, r - 1, 1);
      dayCell.font = { bold: true };
      dayCell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      for (let k = dayStart; k < r; k++) { ws.getCell(k, 1).border = BORDERS; ws.getCell(k, 1).fill = solid('E8EEF6'); }
    });
    return r;
  }

  function title(ws, text, sub) {
    ws.getCell('A1').value = text;
    ws.getCell('A1').font = { bold: true, size: 14 };
    ws.getCell('A2').value = sub;
    ws.getCell('A2').font = { italic: true, color: GREY };
  }

  const landscape = (ws) => { ws.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 }; };

  function newWorkbook(ExcelJS) {
    const wb = new ExcelJS.Workbook();
    wb.creator = 'Расписание';
    wb.created = new Date();
    return wb;
  }

  /** Документ для преподавателя. */
  function buildTeacherWorkbook(ExcelJS, analysis, lessons, label) {
    const wb = newWorkbook(ExcelJS);
    const ws = wb.addWorksheet('Расписание', { views: [{ state: 'frozen', xSplit: 2, ySplit: 4 }] });
    title(ws, 'Расписание: ' + label, 'Неделя ' + analysis.sheetName + ' · пар в неделю: ' + lessons.length);
    writeTimetable(ws, analysis, lessons, 'teacher', 4);
    landscape(ws);

    const ls = wb.addWorksheet('Список', { views: [{ state: 'frozen', ySplit: 1 }] });
    const cols = [['День', 14], ['Дата', 8], ['Пара', 7], ['Смена', 11], ['Группа', 18], ['Предмет', 60], ['Кабинет', 11], ['Преподаватель', 22], ['Место', 12], ['Как в расписании', 70]];
    ls.columns = cols.map(([header, width]) => ({ header, width }));
    ls.getRow(1).height = 22;
    ls.getRow(1).eachCell((cell) => {
      cell.fill = HEAD_FILL;
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
      cell.border = BORDERS;
    });
    lessons.forEach((l) => {
      const d = analysis.days.find((x) => x.dow === l.dow) || {};
      const row = ls.addRow([d.name || '', d.date || '', slotLabel(l), l.shiftNo ? l.shiftNo + ' (' + l.shift + ')' : '', l.groups.join(' + '), l.subject, l.room || '', l.teacher || '', ({ A: 'Корпус А', B: 'Корпус Б', online: 'Онлайн' })[l.campus] || '', l.raw]);
      row.eachCell((cell, c) => {
        cell.border = BORDERS;
        cell.alignment = { vertical: 'top', wrapText: true, horizontal: [2, 3, 4, 7, 9].includes(c) ? 'center' : 'left' };
        if (l.fill) cell.fill = solid(l.fill);
        if (c === 5 || c === 7) cell.font = { bold: true };
        if (c === 10) cell.font = { color: GREY, size: 9 };
      });
      row.height = Math.max(18, estimateLines(l.subject, 60) * 15 + 3, estimateLines(l.raw, 70) * 12 + 3);
    });
    if (lessons.length) ls.autoFilter = { from: { row: 1, column: 1 }, to: { row: lessons.length + 1, column: cols.length } };
    landscape(ls);
    return wb;
  }

  /** Документ для студентов: по листу на группу. groups = [{ group, lessons }]. */
  function buildGroupsWorkbook(ExcelJS, analysis, groups) {
    const wb = newWorkbook(ExcelJS);
    const used = new Set();
    groups.forEach((g) => {
      let name = g.group.replace(/[\\/*?:[\]]/g, '').trim().slice(0, 28) || 'Группа';
      for (let i = 2; used.has(name.toLowerCase()); i++) name = name.slice(0, 26) + ' ' + i;
      used.add(name.toLowerCase());
      const ws = wb.addWorksheet(name, { views: [{ state: 'frozen', xSplit: 2, ySplit: 4 }] });
      title(ws, 'Группа ' + g.group, 'Неделя ' + analysis.sheetName);
      writeTimetable(ws, analysis, g.lessons, 'group', 4);
      landscape(ws);
    });
    return wb;
  }

  /** Все пары выбранного места проведения: плоская таблица с фильтрами. */
  function buildCampusWorkbook(ExcelJS, analysis, lessons, campusName) {
    const wb = newWorkbook(ExcelJS);
    const ws = wb.addWorksheet(campusName.replace(/[\\/*?:[\]]/g, ''), { views: [{ state: 'frozen', ySplit: 4 }] });
    title(ws, campusName, 'Неделя ' + analysis.sheetName + ' · пар: ' + lessons.length);
    const cols = [['День', 14], ['Дата', 8], ['Смена', 11], ['Пара', 7], ['Группа', 26], ['Предмет', 60], ['Кабинет', 11], ['Преподаватель', 22], ['Место', 12]];
    cols.forEach(([h, w], i) => {
      ws.getColumn(i + 1).width = w;
      const c = ws.getCell(4, i + 1);
      c.value = h; c.fill = HEAD_FILL; c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      c.alignment = { horizontal: 'center', vertical: 'middle' }; c.border = BORDERS;
    });
    ws.getRow(4).height = 22;
    lessons.forEach((l, i) => {
      const d = analysis.days.find((x) => x.dow === l.dow) || {};
      const vals = [d.name || '', d.date || '', l.shiftNo ? l.shiftNo + ' (' + l.shift + ')' : '', slotLabel(l), l.groups.join(' + '), l.subject, l.room || '', l.teacher || (/^ПП/i.test(l.subject) ? 'практика' : ''), ({ A: 'Корпус А', B: 'Корпус Б', online: 'Онлайн' })[l.campus] || ''];
      const r = 5 + i;
      vals.forEach((v, k) => {
        const c = ws.getCell(r, k + 1);
        c.value = v; c.border = BORDERS;
        c.alignment = { vertical: 'top', wrapText: true, horizontal: [1, 5, 6, 8].includes(k + 1) ? 'left' : 'center' };
        if (l.fill) c.fill = solid(l.fill);
        if (k === 4 || k === 6) c.font = { bold: true };
      });
      ws.getRow(r).height = Math.max(18, estimateLines(l.subject, 60) * 15 + 3, estimateLines(vals[4], 26) * 15 + 3);
    });
    if (lessons.length) ws.autoFilter = { from: { row: 4, column: 1 }, to: { row: 4 + lessons.length, column: cols.length } };
    landscape(ws);
    return wb;
  }

  // Имя файла: только буквы, цифры, пробел и . _ -
  function safeFileName(s) {
    return String(s).replace(/[^\p{L}\p{N} ._-]+/gu, '').replace(/\s+/g, ' ').trim();
  }

  return { buildCampusWorkbook, buildTeacherWorkbook, buildGroupsWorkbook, safeFileName };
});
