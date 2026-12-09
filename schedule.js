/*
 * Логика разбора расписания колледжа и сборки личного расписания преподавателя.
 * Работает и в браузере (window.Schedule), и в Node (module.exports) — нужен ExcelJS.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.Schedule = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  // ---------- утилиты ----------
  const DAY_RE = /^\s*(пн|вт|ср|чт|пт|сб|дс|дб|сс|бб|жм|сн)\.?\s/i;
  const DAY_NAMES = {
    пн: 'Понедельник', дс: 'Понедельник', дб: 'Понедельник',
    вт: 'Вторник', сс: 'Вторник',
    ср: 'Среда',
    чт: 'Четверг', бб: 'Четверг',
    пт: 'Пятница', жм: 'Пятница',
    сб: 'Суббота', сн: 'Суббота',
  };
  const TIME_RE = /^\s*(\d{1,2})\s*[-:.]\s*(\d{2})\s*$/;
  const GROUP_RE = /^\s*[А-ЯЁӘҒҚҢӨҰҮҺІA-Z]{2,4}\s*-?\s*\d{2}/;
  const NAME_RE = /[А-ЯЁӘҒҚҢӨҰҮҺІ][а-яёәғқңөұүһі]+\s+[А-ЯЁӘҒҚҢӨҰҮҺІ]\.?\s?[А-ЯЁӘҒҚҢӨҰҮҺІ]?\.?(?=\s|$|[,;])/g;

  const NOT_NAMES = /^(консультация|экзамен|практическое|практика|оқу|кураторлық|кураторский|информатика|химия|физика|биология|география|математика)(?=\s|$)/i;

  function text(v) {
    if (v == null) return '';
    if (typeof v === 'string') return v;
    if (typeof v === 'number') return String(v);
    if (v instanceof Date) return v.toLocaleDateString('ru-RU');
    if (v.richText) return v.richText.map((t) => t.text).join('');
    if (v.text != null) return text(v.text);
    if (v.result != null) return text(v.result);
    return String(v);
  }

  // Казахские буквы → русские, чтобы «Миржанұлы» нашёлся и как «Миржанулы»
  function norm(s) {
    return String(s)
      .toLowerCase()
      .replace(/ё/g, 'е').replace(/[ұү]/g, 'у').replace(/қ/g, 'к').replace(/ғ/g, 'г')
      .replace(/ң/g, 'н').replace(/ә/g, 'а').replace(/ө/g, 'о').replace(/һ/g, 'х').replace(/і/g, 'и')
      .replace(/[.\s]+/g, ' ')
      .trim();
  }

  function cleanSpaces(s) {
    return String(s).replace(/\s+/g, ' ').trim();
  }

  // ---------- цвета ----------
  const DEFAULT_THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '5B9BD5', 'ED7D31', 'A5A5A5', 'FFC000', '4472C4', '70AD47', '0563C1', '954F72'];
  const INDEXED = { 9: 'FFFFFF', 22: 'C0C0C0', 23: '808080', 42: 'CCFFCC', 43: 'FFFF99', 50: '99CC00', 55: '969696', 57: '339966' };

  function readTheme(wb) {
    try {
      const themes = wb._themes || {};
      const xml = themes.theme1 || Object.values(themes)[0];
      if (!xml) return DEFAULT_THEME;
      const pick = (tag) => {
        const m = new RegExp('<a:' + tag + '>([\\s\\S]*?)</a:' + tag + '>').exec(xml);
        if (!m) return null;
        const c = /lastClr="([0-9A-Fa-f]{6})"/.exec(m[1]) || /val="([0-9A-Fa-f]{6})"/.exec(m[1]);
        return c ? c[1].toUpperCase() : null;
      };
      const order = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
      return order.map((t, i) => pick(t) || DEFAULT_THEME[i]);
    } catch (e) {
      return DEFAULT_THEME;
    }
  }

  function applyTint(hex, tint) {
    if (!tint) return hex;
    let r = parseInt(hex.slice(0, 2), 16) / 255, g = parseInt(hex.slice(2, 4), 16) / 255, b = parseInt(hex.slice(4, 6), 16) / 255;
    const max = Math.max(r, g, b), min = Math.min(r, g, b);
    let h = 0, s = 0, l = (max + min) / 2;
    if (max !== min) {
      const d = max - min;
      s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
      h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4;
      h /= 6;
    }
    l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
    const hue = (p, q, t) => {
      if (t < 0) t += 1; if (t > 1) t -= 1;
      if (t < 1 / 6) return p + (q - p) * 6 * t;
      if (t < 1 / 2) return q;
      if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
      return p;
    };
    if (s === 0) r = g = b = l;
    else {
      const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
      r = hue(p, q, h + 1 / 3); g = hue(p, q, h); b = hue(p, q, h - 1 / 3);
    }
    return [r, g, b].map((x) => Math.round(x * 255).toString(16).padStart(2, '0')).join('').toUpperCase();
  }

  // Возвращает 'RRGGBB' или null (нет заливки / белая)
  function fillColor(cell, theme) {
    const f = cell && cell.fill;
    if (!f || f.type !== 'pattern' || !f.pattern || f.pattern === 'none') return null;
    const c = f.fgColor || f.bgColor;
    if (!c) return null;
    let hex = null;
    if (c.argb) hex = c.argb.slice(-6).toUpperCase();
    else if (c.theme != null) hex = applyTint(theme[c.theme] || 'FFFFFF', c.tint || 0);
    else if (c.indexed != null) hex = INDEXED[c.indexed] || null;
    if (!hex || hex === 'FFFFFF') return null;
    return hex;
  }

  // ---------- разбор листа ----------
  function master(ws, r, c) {
    const cell = ws.getCell(r, c);
    return cell.master || cell;
  }

  function findLayout(ws) {
    const maxR = Math.min(ws.rowCount, 1000), maxC = Math.min(ws.columnCount, 400);
    // строка с названиями групп — та, где их больше всего
    let headerRow = 0, best = 0;
    for (let r = 1; r <= Math.min(maxR, 30); r++) {
      let n = 0;
      for (let c = 1; c <= maxC; c++) if (GROUP_RE.test(text(ws.getCell(r, c).value))) n++;
      if (n > best) { best = n; headerRow = r; }
    }
    if (best < 2) return null;

    const groupCols = [];
    for (let c = 1; c <= maxC; c++) {
      const cell = ws.getCell(headerRow, c);
      if (cell.master && cell.master.address !== cell.address) continue;
      const t = cleanSpaces(text(cell.value));
      if (GROUP_RE.test(t)) groupCols.push({ col: c, name: t });
    }
    // строки и колонки с днями недели
    const dayCols = new Set(), dayRows = new Map();
    for (let r = headerRow + 1; r <= maxR; r++) {
      for (let c = 1; c <= maxC; c++) {
        const cell = ws.getCell(r, c);
        if (cell.master && cell.master.address !== cell.address) continue; // часть объединённой ячейки
        const t = cleanSpaces(text(cell.value));
        if (t && DAY_RE.test(t) && /\d/.test(t)) {
          dayCols.add(c);
          if (!dayRows.has(r)) dayRows.set(r, []);
          dayRows.get(r).push(t);
        }
      }
    }
    // ширина группы: до следующей группы или колонки с днями, не больше 2
    groupCols.forEach((g, i) => {
      const next = i + 1 < groupCols.length ? groupCols[i + 1].col : g.col + 2;
      let end = Math.min(next - 1, g.col + 1);
      for (const dc of dayCols) if (dc > g.col && dc <= end) end = dc - 1;
      g.end = end;
    });
    return { headerRow, groupCols, dayRows, maxR };
  }

  function parseDay(labels, idx) {
    let name = null, date = null;
    for (const l of labels) {
      const m = DAY_RE.exec(l);
      if (m && !name) name = DAY_NAMES[m[1].toLowerCase()];
      // берём самую правдоподобную дату д.мм
      const d = /(\d{1,2})\s*[.,/]\s*(\d{1,2})/.exec(l.slice(m ? m[0].length : 0));
      if (d && !date && +d[1] >= 1 && +d[1] <= 31 && +d[2] >= 1 && +d[2] <= 12) date = d[1] + '.' + d[2].padStart(2, '0');
    }
    return { name: name || 'День ' + (idx + 1), date: date || '' };
  }

  function isTimeRow(ws, r, groupCols) {
    let n = 0;
    for (const g of groupCols) if (TIME_RE.test(text(ws.getCell(r, g.col).value))) n++;
    return n >= Math.max(2, groupCols.length / 3);
  }

  function extractRoom(s) {
    const m = /(?:^|[\s)(])((?:каб\.?\s*)?\d{1,3}(?:\s*[\\/,]\s*\d{1,3})*)\s*(?:каб\.?|кабинет)?\s*$/i.exec(s);
    if (!m) return { room: '', rest: s };
    const room = m[1].replace(/каб\.?\s*/i, '').replace(/\s+/g, '');
    return { room, rest: s.slice(0, m.index + (m[0].length - m[0].trimStart().length)).trim() };
  }

  /** Разбирает книгу. Возвращает { lessons, teachers } */
  function parseWorkbook(wb) {
    const theme = readTheme(wb);
    const lessons = [];
    const teachers = new Map();

    wb.eachSheet((ws) => {
      const L = findLayout(ws);
      if (!L || L.dayRows.size === 0) return;
      const dayStarts = [...L.dayRows.keys()].sort((a, b) => a - b);

      dayStarts.forEach((start, di) => {
        const day = parseDay(L.dayRows.get(start), di);
        const limit = di + 1 < dayStarts.length ? dayStarts[di + 1] : Math.min(L.maxR + 1, start + 12);
        let timeRow = 0;
        const lessonRows = [];
        for (let r = start; r < limit; r++) {
          if (isTimeRow(ws, r, L.groupCols)) { timeRow = r; break; }
          lessonRows.push(r);
        }
        L.groupCols.forEach((g) => {
          const shift = timeRow ? text(ws.getCell(timeRow, g.col).value).trim().replace(/[-.]/, ':') : '';
          lessonRows.forEach((r, pi) => {
            const parts = [], seen = new Set();
            let color = null;
            for (let c = g.col; c <= g.end; c++) {
              const m = master(ws, r, c);
              if (seen.has(m.address)) continue;
              seen.add(m.address);
              const t = cleanSpaces(text(m.value));
              if (t) parts.push(t);
              color = color || fillColor(m, theme) || fillColor(ws.getCell(r, c), theme);
            }
            if (!parts.length) return;
            const full = parts.join(' ');
            const names = [...new Set((full.match(NAME_RE) || []).map(cleanSpaces))].filter((n) => !NOT_NAMES.test(n));
            names.forEach((n) => teachers.set(norm(n), n));
            // предмет = первая часть без ФИО; кабинет — число в конце
            let subj = parts[0];
            names.forEach((n) => { subj = subj.replace(n, ' '); });
            subj = cleanSpaces(subj);
            const { room, rest } = extractRoom(subj);
            lessons.push({
              dayIndex: di, day: day.name, date: day.date, pair: pi + 1, shift,
              group: g.name, subject: cleanSpaces(rest.replace(/\s*каб\.?\s*$/i, '')) || subj,
              room, teachers: names, full, color, sheet: ws.name,
            });
          });
        });
      });
    });
    const list = [...teachers.values()].sort((a, b) => a.localeCompare(b, 'ru'));
    return { lessons, teachers: list };
  }

  /** Совпадает ли урок с преподавателем: по фамилии (+ инициалы, если указаны) */
  function matches(lesson, query) {
    const q = norm(query);
    if (!q) return false;
    const [surname, ...ini] = q.split(' ');
    const initials = ini.join('').replace(/\s/g, '');
    return lesson.teachers.some((t) => {
      const [ts, ...ti] = norm(t).split(' ');
      if (!ts.startsWith(surname) && !surname.startsWith(ts)) return false;
      if (Math.min(ts.length, surname.length) < 4 && ts !== surname) return false;
      return !initials || ti.join('').startsWith(initials);
    }) || (lesson.teachers.length === 0 && norm(lesson.full).includes(q) && q.length >= 4);
  }

  function shiftMin(s) {
    const m = /(\d{1,2})\D(\d{2})/.exec(s || '');
    return m ? +m[1] * 60 + +m[2] : 0;
  }

  function filterFor(parsed, query) {
    return parsed.lessons
      .filter((l) => matches(l, query))
      .sort((a, b) => a.dayIndex - b.dayIndex || shiftMin(a.shift) - shiftMin(b.shift) || a.pair - b.pair || a.group.localeCompare(b.group, 'ru'));
  }

  /** Строит новую книгу ExcelJS с личным расписанием */
  function buildWorkbook(ExcelJS, mine, teacherName, title) {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Мои пары', {
      pageSetup: { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, paperSize: 9 },
      views: [{ state: 'frozen', ySplit: 3 }],
    });
    ws.columns = [
      { key: 'day', width: 16 }, { key: 'date', width: 8 }, { key: 'pair', width: 7 }, { key: 'shift', width: 8 },
      { key: 'group', width: 14 }, { key: 'room', width: 11 }, { key: 'subject', width: 70 },
    ];
    const thin = { style: 'thin', color: { argb: 'FF9E9E9E' } };
    const border = { top: thin, left: thin, bottom: thin, right: thin };

    ws.mergeCells('A1:G1');
    ws.getCell('A1').value = 'Расписание: ' + teacherName + (title ? ' — ' + title : '');
    ws.getCell('A1').font = { bold: true, size: 14 };
    ws.getRow(1).height = 22;

    const head = ws.getRow(3);
    head.values = ['День', 'Дата', 'Пара', 'Смена', 'Группа', 'Кабинет', 'Предмет / РО'];
    head.eachCell((c) => {
      c.font = { bold: true };
      c.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDDEBF7' } };
      c.border = border;
    });

    let r = 4, prevDay = null, dayStartRow = 4;
    const closeDay = (endRow) => {
      if (endRow > dayStartRow) {
        ws.mergeCells(dayStartRow, 1, endRow, 1);
        ws.mergeCells(dayStartRow, 2, endRow, 2);
      }
    };
    if (!mine.length) {
      ws.mergeCells('A4:G4');
      ws.getCell('A4').value = 'На этой неделе пар не найдено';
      ws.getCell('A4').font = { italic: true };
    }
    mine.forEach((l) => {
      if (prevDay !== null && prevDay !== l.dayIndex) { closeDay(r - 1); r++; dayStartRow = r; }
      if (prevDay === null) dayStartRow = r;
      prevDay = l.dayIndex;
      const row = ws.getRow(r);
      row.values = [l.day, l.date, l.pair, l.shift, l.group, l.room || '—', l.subject];
      row.eachCell({ includeEmpty: true }, (c, col) => {
        c.border = border;
        c.alignment = { vertical: 'middle', horizontal: col === 7 ? 'left' : 'center', wrapText: true };
        if (l.color && col >= 3) c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + l.color } };
      });
      row.getCell(5).font = { bold: true };
      row.getCell(6).font = { bold: true };
      row.getCell(1).font = { bold: true };
      r++;
    });
    if (mine.length) closeDay(r - 1);

    r += 1;
    ws.getCell(r, 1).value = 'Всего пар: ' + mine.length;
    ws.getCell(r, 1).font = { italic: true, color: { argb: 'FF666666' } };
    return wb;
  }

  return { parseWorkbook, filterFor, buildWorkbook, matches, norm, extractRoom };
});
