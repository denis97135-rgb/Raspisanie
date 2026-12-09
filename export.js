/*
 * export.js — собирает новый xlsx с парами одного преподавателя.
 * Лист 1 «Расписание» — недельная сетка (дни × пары), лист 2 «Список» — таблица для фильтрации.
 * Цвета заливки (серый, зелёный и любые другие) переносятся из исходного файла.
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

  const shiftTitle = (no, time) => (no === 1 ? '1 смена · с ' + time : no === 2 ? '2 смена · с ' + time : 'Смена не указана');
  const slotLabel = (l) => (l.from === l.to ? String(l.from) : l.from + '–' + l.to);

  // Сколько строк займёт текст при данной ширине колонки (для высоты строки)
  function estimateLines(text, width) {
    return text.split('\n').reduce((n, line) => n + Math.max(1, Math.ceil(line.length / Math.max(8, width * 0.95))), 0);
  }

  function dayTitle(d) { return d.name + (d.date ? '\n' + d.date : ''); }

  /**
   * ExcelJS — конструктор библиотеки, analysis — результат analyzeSheet, lessons — результат selectLessons.
   * Возвращает Workbook.
   */
  function buildWorkbook(ExcelJS, analysis, lessons, teacherLabel, opts) {
    opts = opts || {};
    const wb = new ExcelJS.Workbook();
    wb.creator = 'Расписание преподавателя';
    wb.created = new Date();

    // ---------- Лист 1: сетка ----------
    const byGroups = opts.mode === 'groups';
    const ws = wb.addWorksheet(byGroups ? 'По группам' : 'Расписание', { views: [{ state: 'frozen', xSplit: 1, ySplit: 4 }] });
    const days = analysis.days;
    if (byGroups) buildGroupSheet(ws, analysis, opts.groupRows || [], teacherLabel);
    else {
    const DAY_W = 34;

    ws.getColumn(1).width = 10;
    days.forEach((_, i) => { ws.getColumn(i + 2).width = DAY_W; });

    ws.getCell('A1').value = 'Расписание: ' + teacherLabel;
    ws.getCell('A1').font = { bold: true, size: 14 };
    ws.getCell('A2').value = 'Неделя ' + analysis.sheetName + ' · пар в неделю: ' + lessons.length;
    ws.getCell('A2').font = { italic: true, color: { argb: 'FF666666' } };

    const hr = 4;
    ws.getRow(hr).height = 36;
    const hc = ws.getCell(hr, 1);
    hc.value = 'Пара';
    days.forEach((d, i) => { ws.getCell(hr, i + 2).value = dayTitle(d); });
    for (let c = 1; c <= days.length + 1; c++) {
      const cell = ws.getCell(hr, c);
      cell.fill = HEAD_FILL;
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      cell.border = BORDERS;
    }

    // Если в одну пару попадает несколько занятий (разные смены, потоки), каждому — своя строка,
    // чтобы цвет заливки относился именно к нему.
    let r = hr + 1;
    const nos = [...new Set(lessons.map((l) => l.shiftNo))].sort((a, b) => a - b);
    for (const no of nos) {
    const inShift = lessons.filter((l) => l.shiftNo === no);
    const time = (inShift.find((l) => l.shift) || {}).shift || '';
    const band = ws.getCell(r, 1);
    band.value = shiftTitle(no, time);
    ws.mergeCells(r, 1, r, days.length + 1);
    band.font = { bold: true, size: 12, color: { argb: 'FF1F3A5F' } };
    band.fill = solid('DCE6F2');
    band.alignment = { vertical: 'middle', indent: 1 };
    ws.getRow(r).height = 24;
    r++;
    const lastSlot = Math.max(...inShift.map((l) => l.to));
    for (let s = 1; s <= lastSlot; s++) {
      const perDay = days.map((d) => inShift.filter((l) => l.dow === d.dow && l.from <= s && l.to >= s));
      const k = Math.max(1, ...perDay.map((x) => x.length));
      const rows = [];
      for (let i = 0; i < k; i++) rows.push(r + i);

      const lab = ws.getCell(r, 1);
      lab.value = s + ' пара';
      for (const rr of rows) {
        const c = ws.getCell(rr, 1);
        c.font = { bold: true };
        c.alignment = { horizontal: 'center', vertical: 'middle' };
        c.border = BORDERS;
        c.fill = solid('F2F2F2');
      }
      if (k > 1) ws.mergeCells(r, 1, r + k - 1, 1);

      const heights = rows.map(() => 30);
      days.forEach((d, di) => {
        const list = perDay[di];
        rows.forEach((rr) => {
          const c = ws.getCell(rr, di + 2);
          c.border = BORDERS;
          c.alignment = { vertical: 'top', wrapText: true };
        });
        list.forEach((l, i) => {
          const cell = ws.getCell(rows[i], di + 2);
          const g = l.groups.join(' + ');
          const rich = [{ text: g, font: { bold: true, size: 12 } }];
          let plain = g;
          rich.push({ text: '\n' + l.subject });
          plain += '\n' + l.subject;
          if (l.room) { rich.push({ text: '\nкаб. ' + l.room, font: { bold: true } }); plain += '\nкаб. ' + l.room; }
          cell.value = { richText: rich };
          if (l.fill) cell.fill = solid(l.fill);
          const n = estimateLines(plain, DAY_W) * 15 + 8;
          // одно занятие на несколько строк — растягиваем ячейку на все строки пары
          if (list.length === 1 && k > 1) {
            ws.mergeCells(rows[0], di + 2, rows[k - 1], di + 2);
            const share = Math.ceil(n / k);
            rows.forEach((_, ri) => { heights[ri] = Math.max(heights[ri], share); });
          } else heights[i] = Math.max(heights[i], n);
        });
      });
      rows.forEach((rr, ri) => { ws.getRow(rr).height = Math.min(409, heights[ri]); });
      r += k;
    }
    }

    }
    ws.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 };

    // ---------- Лист 2: список ----------
    const ls = wb.addWorksheet('Список', { views: [{ state: 'frozen', ySplit: 1 }] });
    const cols = [
      ['День', 14], ['Дата', 8], ['Пара', 7], ['Смена', 9], ['Группа', 18], ['Предмет', 60], ['Кабинет', 11], ['Преподаватель', 22], ['Как в расписании', 70],
    ];
    ls.columns = cols.map(([header, width]) => ({ header, width }));
    const head = ls.getRow(1);
    head.height = 22;
    head.eachCell((cell) => {
      cell.fill = HEAD_FILL;
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      cell.alignment = { vertical: 'middle', horizontal: 'center' };
      cell.border = BORDERS;
    });
    lessons.forEach((l) => {
      const d = days.find((x) => x.dow === l.dow) || {};
      const row = ls.addRow([d.name || '', d.date || '', slotLabel(l), l.shiftNo ? l.shiftNo + ' (' + l.shift + ')' : '', l.groups.join(' + '), l.subject, l.room || '', l.teacher || '', l.raw]);
      row.alignment = { vertical: 'top', wrapText: true };
      row.eachCell((cell, c) => {
        cell.border = BORDERS;
        if (l.fill) cell.fill = solid(l.fill);
        if (c === 3 || c === 4 || c === 7 || c === 2) cell.alignment = { vertical: 'top', horizontal: 'center', wrapText: true };
        if (c === 5 || c === 7) cell.font = { bold: true };
        if (c === 9) cell.font = { color: { argb: 'FF666666' }, size: 9 };
      });
      row.height = Math.max(18, estimateLines(l.subject, 60) * 15 + 3, estimateLines(l.raw, 70) * 12 + 3);
    });
    if (lessons.length) ls.autoFilter = { from: { row: 1, column: 1 }, to: { row: lessons.length + 1, column: cols.length } };
    ls.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 };

    return wb;
  }


  const SHORT = ['Пн', 'Вт', 'Ср', 'Чт', 'Пт', 'Сб', 'Вс'];

  function buildGroupSheet(ws, analysis, rows, label) {
    ws.views = [{ state: 'frozen', ySplit: 3 }];
    const widths = [14, 8, 8, 56, 10, 26];
    widths.forEach((w, i) => { ws.getColumn(i + 1).width = w; });
    ws.getCell('A1').value = 'Расписание по группам: ' + label;
    ws.getCell('A1').font = { bold: true, size: 14 };
    ws.getCell('A2').value = 'Неделя ' + analysis.sheetName + ' · ваши пары выделены жирным и значком ●';
    ws.getCell('A2').font = { italic: true, color: { argb: 'FF666666' } };
    const heads = ['День', 'Смена', 'Пара', 'Предмет', 'Каб.', 'Преподаватель'];
    heads.forEach((h, i) => {
      const c = ws.getCell(3, i + 1);
      c.value = h; c.fill = HEAD_FILL; c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      c.alignment = { horizontal: 'center', vertical: 'middle' }; c.border = BORDERS;
    });
    let r = 4, cur = null;
    rows.forEach((l) => {
      if (l.group !== cur) {
        cur = l.group;
        const b = ws.getCell(r, 1);
        b.value = 'Группа ' + cur;
        ws.mergeCells(r, 1, r, 6);
        b.font = { bold: true, size: 12, color: { argb: 'FF1F3A5F' } };
        b.fill = solid('DCE6F2'); b.alignment = { vertical: 'middle', indent: 1 };
        ws.getRow(r).height = 22; r++;
      }
      const d = analysis.days.find((x) => x.dow === l.dow) || {};
      const vals = [SHORT[l.dow] + (d.date ? ' ' + d.date : ''), l.shiftNo ? l.shiftNo + ' (' + l.shift + ')' : '', slotLabel(l),
        (l.mine ? '● ' : '') + l.subject, l.room || '', l.teacher || (/^ПП/i.test(l.subject) ? 'практика' : '—')];
      vals.forEach((v, i) => {
        const c = ws.getCell(r, i + 1);
        c.value = v; c.border = BORDERS;
        c.alignment = { vertical: 'top', wrapText: true, horizontal: i === 3 || i === 5 ? 'left' : 'center' };
        if (l.fill) c.fill = solid(l.fill);
        if (l.mine) c.font = { bold: true };
      });
      ws.getRow(r).height = Math.max(18, estimateLines(vals[3], 56) * 15 + 3);
      r++;
    });
  }

  // Имя файла: только буквы, цифры, пробел и . _ -
  function safeFileName(s) {
    return String(s).replace(/[^\p{L}\p{N} ._-]+/gu, '').replace(/\s+/g, ' ').trim();
  }

  return { buildWorkbook, safeFileName };
});
