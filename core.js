/*
 * core.js — разбор общего расписания колледжа и выбор пар одного преподавателя.
 * Ничего не знает про браузер: работает с листом ExcelJS, поэтому тот же код
 * запускается и на странице, и в Node (tests/run.js).
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.ScheduleCore = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  // ---------- справочники ----------
  // Сокращения дней недели: русские и казахские (Дб, Сс, Ср, Бб, Жм ...)
  const DOW = {
    'пн': 0, 'дс': 0, 'дб': 0,
    'вт': 1, 'сс': 1,
    'ср': 2,
    'чт': 3, 'бс': 3, 'бб': 3,
    'пт': 4, 'жм': 4,
    'сб': 5, 'сн': 5,
    'вс': 6, 'жс': 6, 'жк': 6,
  };
  const DOW_NAMES = ['Понедельник', 'Вторник', 'Среда', 'Четверг', 'Пятница', 'Суббота', 'Воскресенье'];

  const DAY_RE = /^\s*([A-Za-zА-Яа-яЁёӘәҒғҚқҢңӨөҰұҮүҺһІі]{2})\s*(\d{1,3})\s*[.\/]\s*(\d{1,2})\s*$/;
  const TIME_RE = /^\s*(\d{1,2})\s*[-–.:]\s*(\d{2})\s*$/;

  // Казахские буквы приводим к русским, чтобы «АҰ» == «АУ», «Қиыкбаев» == «Киыкбаев»
  const LETTER_MAP = { 'ә': 'а', 'ғ': 'г', 'қ': 'к', 'ң': 'н', 'ө': 'о', 'ұ': 'у', 'ү': 'у', 'һ': 'х', 'і': 'и', 'ё': 'е' };

  // Нормализация «1 в 1»: длина строки не меняется, поэтому индексы совпадают с оригиналом.
  function norm1(s) {
    let out = '';
    for (const ch of String(s).toLowerCase()) {
      if (LETTER_MAP[ch]) out += LETTER_MAP[ch];
      else if (/[a-zа-я0-9]/.test(ch)) out += ch;
      else out += ' ';
    }
    return out;
  }
  const NAME_RE = /[А-ЯЁӘҒҚҢӨҰҮҺІ][а-яёәғқңөұүһі]+(?:-[А-ЯЁӘҒҚҢӨҰҮҺІ][а-яёәғқңөұүһі]+)?\s+[А-ЯЁӘҒҚҢӨҰҮҺІ]\.?\s?[А-ЯЁӘҒҚҢӨҰҮҺІ]\.?(?![а-яёәғқңөұүһі])/g;
  const clean = (s) => String(s == null ? '' : s).replace(/\s+/g, ' ').trim();
  const esc = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

  // ---------- цвета ----------
  const THEME_ORDER = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink'];
  const DEFAULT_THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'];

  function parseTheme(xml) {
    if (!xml) return DEFAULT_THEME.slice();
    const res = DEFAULT_THEME.slice();
    THEME_ORDER.forEach((name, i) => {
      const m = new RegExp('<a:' + name + '>\\s*<a:(?:srgbClr val|sysClr[^>]*lastClr)="([0-9A-Fa-f]{6})"').exec(xml);
      if (m) res[i] = m[1].toUpperCase();
    });
    return res;
  }

  function applyTint(hex, tint) {
    if (!tint) return hex;
    let r = parseInt(hex.slice(0, 2), 16) / 255, g = parseInt(hex.slice(2, 4), 16) / 255, b = parseInt(hex.slice(4, 6), 16) / 255;
    const mx = Math.max(r, g, b), mn = Math.min(r, g, b);
    let h = 0, s = 0, l = (mx + mn) / 2;
    if (mx !== mn) {
      const d = mx - mn;
      s = l > 0.5 ? d / (2 - mx - mn) : d / (mx + mn);
      if (mx === r) h = (g - b) / d + (g < b ? 6 : 0);
      else if (mx === g) h = (b - r) / d + 2;
      else h = (r - g) / d + 4;
      h /= 6;
    }
    l = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint;
    const f = (p, q, t) => {
      if (t < 0) t += 1; if (t > 1) t -= 1;
      if (t < 1 / 6) return p + (q - p) * 6 * t;
      if (t < 1 / 2) return q;
      if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
      return p;
    };
    let R, G, B;
    if (s === 0) R = G = B = l;
    else {
      const q = l < 0.5 ? l * (1 + s) : l + s - l * s, p = 2 * l - q;
      R = f(p, q, h + 1 / 3); G = f(p, q, h); B = f(p, q, h - 1 / 3);
    }
    const x = (v) => Math.round(Math.max(0, Math.min(1, v)) * 255).toString(16).padStart(2, '0');
    return (x(R) + x(G) + x(B)).toUpperCase();
  }

  // Цвет заливки ячейки в виде 'RRGGBB' или null (нет заливки / белый)
  function cellFill(cell, theme) {
    const f = cell.fill;
    if (!f || f.type !== 'pattern' || !f.pattern || f.pattern === 'none') return null;
    const fg = f.fgColor;
    if (!fg) return null;
    let rgb = null;
    if (fg.argb) rgb = String(fg.argb).slice(-6);
    else if (fg.theme != null) rgb = applyTint(theme[fg.theme] || 'FFFFFF', fg.tint || 0);
    if (!rgb) return null;
    rgb = rgb.toUpperCase();
    return rgb === 'FFFFFF' ? null : rgb;
  }

  // ---------- вспомогательное ----------
  function colNum(letters) {
    let n = 0;
    for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n;
  }

  function mergeMap(ws) {
    const map = new Map();
    for (const a of (ws.model && ws.model.merges) || []) {
      const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(a);
      if (!m) continue;
      const rng = { c1: colNum(m[1]), r1: +m[2], c2: colNum(m[3]), r2: +m[4] };
      for (let r = rng.r1; r <= rng.r2; r++) for (let c = rng.c1; c <= rng.c2; c++) map.set(r * 10000 + c, rng);
    }
    return map;
  }

  const pad2 = (n) => String(n).padStart(2, '0');

  function fmtTime(s) {
    const m = TIME_RE.exec(s || '');
    return m ? (+m[1]) + ':' + m[2] : '';
  }

  // Кабинет — число в конце записи: «Химия 401», «Физика501», «… 311каб», «403\405».
  // Номера вида «ПМ 01», «РО 1.1» кабинетом не считаются.
  const ROOM_RE = /(?:^|[^\d.])(\d{1,3}(?:\s*[\\\/,]\s*\d{1,3})*)\s*(?:каб(?:инет)?\.?)?\s*$/i;
  function parseRoom(text) {
    const m = ROOM_RE.exec(text);
    if (!m) return null;
    const at = m.index + m[0].indexOf(m[1]);
    const before = text.slice(0, at);
    if (/(?:^|[\s(])(ПМ|РО|ОН|№)\s*$/i.test(before)) return null;
    return { room: m[1].replace(/\s*[\\\/,]\s*/g, ' / '), rest: before.trim() };
  }

  // ---------- разбор листа ----------
  /**
   * Находит блоки «день → группы → пары» на листе.
   * ws — лист ExcelJS, themeXml — xml темы книги (для цветов).
   */
  function analyzeSheet(ws, themeXml) {
    const theme = parseTheme(themeXml);
    const merges = mergeMap(ws);
    const maxR = Math.min(ws.rowCount || 0, 600), maxC = Math.min(ws.columnCount || 0, 300);

    const info = (r, c) => {
      const rng = merges.get(r * 10000 + c);
      if (!rng) return { master: true, r1: r, c1: c, r2: r, c2: c };
      return { master: rng.r1 === r && rng.c1 === c, r1: rng.r1, c1: rng.c1, r2: rng.r2, c2: rng.c2 };
    };
    // Хвост объединённой ячейки не читаем (у пустого объединения ExcelJS падает), текст берём у главной
    const textAt = (r, c) => {
      if (!info(r, c).master) return '';
      try { return clean(ws.getCell(r, c).text); } catch (e) { return ''; }
    };

    // 1. ячейки с днями недели («Пн 7.12», «Дб 7.12»)
    const dayCells = [];
    for (let r = 1; r <= maxR; r++) {
      for (let c = 1; c <= maxC; c++) {
        const i = info(r, c);
        if (!i.master) continue;
        const t = textAt(r, c);
        if (!t) continue;
        const m = DAY_RE.exec(t);
        if (!m || DOW[m[1].toLowerCase()] === undefined) continue;
        dayCells.push({ r1: i.r1, r2: i.r2, c: i.c1, dow: DOW[m[1].toLowerCase()], day: +m[2], month: +m[3], label: t });
      }
    }
    if (!dayCells.length) return null;

    // последняя строка, где вообще есть данные
    let lastDataRow = 0;
    for (let r = maxR; r >= 1 && !lastDataRow; r--) {
      for (let c = 1; c <= maxC; c++) if (textAt(r, c)) { lastDataRow = r; break; }
    }
    // у несклеенных дней конец = строка перед следующим днём в той же колонке
    const byCol = new Map();
    dayCells.forEach((d) => { if (!byCol.has(d.c)) byCol.set(d.c, []); byCol.get(d.c).push(d); });
    byCol.forEach((arr) => {
      arr.sort((a, b) => a.r1 - b.r1);
      arr.forEach((d, i) => {
        if (d.r2 === d.r1) d.r2 = i + 1 < arr.length ? arr[i + 1].r1 - 1 : lastDataRow;
      });
    });

    // 2. блоки: колонка дня + группы справа от неё
    const dayCols = [...byCol.keys()].sort((a, b) => a - b);
    const groupsAll = [];
    const rawLessons = [];

    dayCols.forEach((dc, bi) => {
      const bc1 = dc + 1;
      const bc2 = bi + 1 < dayCols.length ? dayCols[bi + 1] - 1 : maxC;
      const days = byCol.get(dc);
      const firstTop = Math.min(...days.map((d) => d.r1));

      // строка с названиями групп — ближайшая непустая над первым днём
      let hr = 0;
      for (let r = firstTop - 1; r >= Math.max(1, firstTop - 3) && !hr; r--) {
        for (let c = bc1; c <= bc2; c++) if (info(r, c).master && textAt(r, c)) { hr = r; break; }
      }
      if (!hr) return;

      const groups = [];
      for (let c = bc1; c <= bc2; c++) {
        const i = info(hr, c);
        const t = textAt(hr, c);
        if (i.master && t) groups.push({ name: t, c1: c, c2: i.c2 > c ? i.c2 : c + 1 });
      }
      groups.forEach((g, i) => {
        const next = i + 1 < groups.length ? groups[i + 1].c1 - 1 : bc2;
        g.c2 = Math.min(g.c2, next, bc2);
      });
      groups.forEach((g) => groupsAll.push(g.name));

      days.forEach((d) => {
        // последняя строка дня — «8-00 / 13-00» (начало смены), если она есть
        let hasShift = false;
        for (let c = bc1; c <= bc2 && !hasShift; c++) if (TIME_RE.test(textAt(d.r2, c))) hasShift = true;
        const shiftRow = hasShift ? d.r2 : 0;
        const slotRows = [];
        for (let r = d.r1; r <= (hasShift ? d.r2 - 1 : d.r2); r++) slotRows.push(r);

        // ячейки пар (склеенные берём один раз)
        const items = [];
        slotRows.forEach((r, ri) => {
          for (let c = bc1; c <= bc2; c++) {
            const i = info(r, c);
            if (!i.master) continue;
            const t = textAt(r, c);
            if (!t) continue;
            const lastSlot = Math.min(i.r2, slotRows[slotRows.length - 1]);
            items.push({ s1: ri + 1, s2: lastSlot - d.r1 + 1, c1: i.c1, c2: i.c2, text: t, fill: cellFill(ws.getCell(r, c), theme) });
          }
        });

        groups.forEach((g) => {
          const shift = shiftRow ? fmtTime(textAt(shiftRow, g.c1)) : '';
          const mine = items.filter((it) => it.c1 <= g.c2 && it.c2 >= g.c1).sort((a, b) => a.c1 - b.c1);
          const nSlots = slotRows.length;
          // что стоит в каждом слоте этой группы
          const perSlot = [];
          for (let s = 1; s <= nSlots; s++) perSlot.push(mine.filter((it) => it.s1 <= s && it.s2 >= s));
          // одинаковые подряд идущие слоты — одна запись «пара 1–4»
          let s = 1;
          while (s <= nSlots) {
            const cur = perSlot[s - 1];
            if (!cur.length) { s++; continue; }
            const sig = cur.map((x) => x.text).join('|');
            let e = s;
            while (e + 1 <= nSlots && perSlot[e].length && perSlot[e].map((x) => x.text).join('|') === sig) e++;
            rawLessons.push({ dow: d.dow, dayNum: d.day, dayMonth: d.month, from: s, to: e, group: g.name, shift, items: cur, sig });
            s = e + 1;
          }
        });
      });
    });

    // 3. одна и та же пара у нескольких групп (потоки) — склеиваем
    const merged = new Map();
    rawLessons.forEach((l) => {
      const key = [l.dow, l.from, l.to, l.shift, l.sig].join('#');
      const ex = merged.get(key);
      if (ex) { if (!ex.groups.includes(l.group)) ex.groups.push(l.group); }
      else merged.set(key, { dow: l.dow, from: l.from, to: l.to, groups: [l.group], shift: l.shift, items: l.items });
    });
    const lessons = [...merged.values()].map((l) => {
      const texts = l.items.map((i) => i.text);
      const fillItem = l.items.find((i) => i.fill);
      return { dow: l.dow, from: l.from, to: l.to, groups: l.groups, shift: l.shift, texts, full: texts.join(' '), fill: fillItem ? fillItem.fill : null };
    });

    // 4. дни недели с датами (даты берём из любого блока; опечатки вроде «103.12» пропускаем)
    const dayMap = new Map();
    dayCells.slice().sort((a, b) => a.dow - b.dow).forEach((d) => {
      const ok = d.day >= 1 && d.day <= 31 && d.month >= 1 && d.month <= 12;
      const ex = dayMap.get(d.dow);
      if (!ex) dayMap.set(d.dow, { dow: d.dow, name: DOW_NAMES[d.dow], date: ok ? pad2(d.day) + '.' + pad2(d.month) : '' });
      else if (!ex.date && ok) ex.date = pad2(d.day) + '.' + pad2(d.month);
    });
    const days = [...dayMap.values()].sort((a, b) => a.dow - b.dow);

    // 5. список преподавателей «Фамилия ИО» для подсказок
    const cnt = new Map();
    lessons.forEach((l) => {
      const seen = new Set();
      (l.full.match(NAME_RE) || []).forEach((n) => {
        n = clean(n);
        // «Консультация ПМ», «Экзамен ПМ» и т.п. — это не фамилии
        if (/^(Консультация|Экзамен|Зачет|Зачёт|Практика|Кураторский|Кураторлық)/i.test(n)) return;
        if (/\s(ПМ|РО|ОН|ПП|КГ|ГР)$/.test(n)) return;
        if (seen.has(n)) return;
        seen.add(n);
        cnt.set(n, (cnt.get(n) || 0) + 1);
      });
    });
    const teachers = [...cnt.entries()].map(([name, count]) => ({ name, count })).sort((a, b) => a.name.localeCompare(b.name, 'ru'));

    const gc = new Map();
    lessons.forEach((l) => l.groups.forEach((g) => gc.set(g, (gc.get(g) || 0) + 1)));
    const groups = [...gc.entries()].map(([name, count]) => ({ name, count })).sort((a, b) => a.name.localeCompare(b.name, 'ru'));
    return { sheetName: ws.name, days, lessons, teachers, groups, groupCount: groups.length };
  }

  // ---------- выбор пар преподавателя ----------
  function compileQuery(input) {
    return String(input || '').split(/[;,\n]+/).map((q) => {
      const t = norm1(q).trim().split(/\s+/).filter(Boolean);
      if (!t.length) return null;
      const sur = t[0];
      const ini = t.slice(1).join('').replace(/[^a-zа-я]/g, '');
      let p = esc(sur);
      if (ini) {
        p += ' *' + ini.split('').map(esc).join(' *');
        if (ini.length === 1) p += '(?: *[a-zа-я](?![a-zа-я]))?';
      }
      return {
        sur, ini,
        test: new RegExp('(^|[^a-zа-я0-9])(' + p + ')(?![a-zа-я])'),
        // для вырезания имени из названия предмета (вместе с инициалами)
        cut: new RegExp('(^|[^a-zа-я0-9])(' + esc(sur) + '(?: *[a-zа-я]{1,2}(?![a-zа-я]))?)'),
      };
    }).filter(Boolean);
  }

  // 8:00 → 1 смена, 13:00 → 2 смена, времени нет → 0
  function shiftNo(t) {
    const h = parseInt(t, 10);
    return isNaN(h) ? 0 : h < 12 ? 1 : 2;
  }
  function shiftTitle(no, time) {
    if (no === 1) return '1 смена · с ' + time;
    if (no === 2) return '2 смена · с ' + time;
    return 'Смена не указана';
  }

  // Цвет заливки → место проведения: без цвета — корпус А, серый — корпус Б, зелёный — онлайн
  function campusOf(fill) {
    if (!fill) return 'A';
    const r = parseInt(fill.slice(0, 2), 16), g = parseInt(fill.slice(2, 4), 16), b = parseInt(fill.slice(4, 6), 16);
    if (Math.max(r, g, b) - Math.min(r, g, b) < 24) return 'B';           // серый
    if (g > r + 20 && g > b + 20) return 'online';                          // зелёный
    return 'other';
  }
  const CAMPUS_NAMES = { A: 'Корпус А', B: 'Корпус Б', online: 'Онлайн', other: 'Другая отметка' };

  const BAD_NAME = /^(Консультация|Экзамен|Зачет|Зачёт|Практика|Кураторский|Кураторлық)|\s(ПМ|РО|ОН|ПП|КГ|ГР)$/i;

  // Превращает сырую запись расписания в удобные поля. q — запрос преподавателя (или null).
  function describe(l, q) {
    const first = l.texts[0];
    let teacher = '';
    const ri = parseRoom(first);
    let subject = ri ? ri.rest : first;
    let room = ri ? ri.room : '';
    if (!room && l.texts[1]) {
      const r2 = parseRoom(l.texts[1]);
      if (r2) room = r2.room;
    }
    const names = [];
    (l.full.match(NAME_RE) || []).forEach((x) => { x = clean(x); if (!BAD_NAME.test(x) && !names.includes(x)) names.push(x); });
    teacher = names.join(', ');
    // имя преподавателя, вписанное прямо в ячейку предмета, из названия убираем
    let cutText = '';
    const cutRe = [];
    if (q) cutRe.push(q.cut);
    names.forEach((n) => cutRe.push(new RegExp('(^|[^a-zа-я0-9])(' + esc(norm1(n).trim().split(/\s+/)[0]) + '(?: *[a-zа-я]{1,2}(?![a-zа-я]))?)')));
    cutRe.forEach((re) => {
      const m = re.exec(norm1(subject));
      if (m) {
        const st = m.index + m[1].length;
        if (!cutText) cutText = clean(subject.slice(st, st + m[2].length));
        subject = (subject.slice(0, st) + subject.slice(st + m[2].length)).replace(/\s+/g, ' ').trim();
      }
    });
    if (!teacher) teacher = cutText;
    subject = subject.replace(/[\s,;:\-–]+$/, '');
    return {
      dow: l.dow, from: l.from, to: l.to, groups: l.groups, shift: l.shift, shiftNo: shiftNo(l.shift),
      subject: subject || first, room, teacher, raw: l.texts.join(' · '), fill: l.fill, campus: campusOf(l.fill),
    };
  }

  /** Пары преподавателя. */
  function selectLessons(analysis, input) {
    const qs = compileQuery(input);
    if (!qs.length) return [];
    const out = [];
    analysis.lessons.forEach((l) => {
      const n = norm1(l.full);
      const q = qs.find((x) => x.test.test(n));
      if (q) out.push(Object.assign(describe(l, q), { mine: true }));
    });
    out.sort((a, b) => a.dow - b.dow || a.shiftNo - b.shiftNo || a.from - b.from || a.groups[0].localeCompare(b.groups[0], 'ru'));
    return out;
  }

  /** Все пары файла в выбранном месте проведения (A / B / online), без разницы группа и преподаватель. */
  function campusLessons(analysis, campus) {
    const out = [];
    analysis.lessons.forEach((l) => { if (campusOf(l.fill) === campus) out.push(describe(l, null)); });
    out.sort((a, b) => a.dow - b.dow || a.shiftNo - b.shiftNo || a.from - b.from || a.groups[0].localeCompare(b.groups[0], 'ru'));
    return out;
  }
  function campusCounts(analysis) {
    const n = { A: 0, B: 0, online: 0 };
    analysis.lessons.forEach((l) => { const k = campusOf(l.fill); if (n[k] !== undefined) n[k]++; });
    return n;
  }

  // «403 / 405» → ['403','405']; регистр и слово «каб» не важны
  const roomTokens = (r) => String(r || '').toLowerCase().replace(/каб(?:инет)?\.?/g, ' ').split(/[\\\/,\s]+/).filter(Boolean);

  /** Кабинеты файла для подсказок: [{ room, count }] по возрастанию номера. */
  function roomList(analysis) {
    const m = new Map();
    analysis.lessons.forEach((l) => {
      const r = describe(l, null).room;
      new Set(roomTokens(r)).forEach((t) => m.set(t, (m.get(t) || 0) + 1));
    });
    return [...m.entries()].map(([room, count]) => ({ room, count }))
      .sort((a, b) => a.room.localeCompare(b.room, 'ru', { numeric: true }));
  }

  /** Все пары недели в одном кабинете (любая группа, любой преподаватель). */
  function roomLessons(analysis, input) {
    const want = roomTokens(input);
    if (!want.length) return [];
    const out = [];
    analysis.lessons.forEach((l) => {
      const d = describe(l, null);
      const have = roomTokens(d.room);
      if (want.every((w) => have.includes(w))) out.push(d);
    });
    out.sort((a, b) => a.dow - b.dow || a.shiftNo - b.shiftNo || a.from - b.from || a.groups[0].localeCompare(b.groups[0], 'ru'));
    return out;
  }

  // Запрос со цифрой («ПО 41к», «ВТ 32») — это группа, без цифр — фамилия преподавателя
  function queryKind(input) { return /\d/.test(String(input || '')) ? 'group' : 'teacher'; }

  // «ПО 41к» == «по41к» == «PO 41k» (латинские двойники букв приводим к русским)
  const LAT = { a: 'а', b: 'в', c: 'с', e: 'е', h: 'н', k: 'к', m: 'м', o: 'о', p: 'р', t: 'т', x: 'х', y: 'у' };
  const normG = (s) => norm1(s).replace(/[a-z]/g, (ch) => LAT[ch] || ch).replace(/\s+/g, '');

  /** Какие группы файла подходят под запрос (точное совпадение важнее начала названия). */
  function findGroups(analysis, input) {
    const res = [];
    String(input || '').split(/[;,\n]+/).forEach((piece) => {
      const p = normG(piece);
      if (!p) return;
      const all = analysis.groups.map((g) => g.name);
      let hit = all.filter((n) => normG(n) === p);
      if (!hit.length) hit = all.filter((n) => normG(n).startsWith(p));
      hit.forEach((n) => { if (!res.includes(n)) res.push(n); });
    });
    return res;
  }

  /** Полное расписание групп: [{ group, lessons: [...] }], у каждой пары есть преподаватель (если указан). */
  function groupSchedule(analysis, input) {
    return findGroups(analysis, input).map((g) => {
      const lessons = [];
      analysis.lessons.forEach((l) => {
        if (!l.groups.includes(g)) return;
        lessons.push(Object.assign(describe(l, null), { groups: [g], group: g }));
      });
      lessons.sort((x, y) => x.dow - y.dow || x.shiftNo - y.shiftNo || x.from - y.from);
      return { group: g, lessons };
    });
  }

  // Похожие фамилии, если ничего не нашли (опечатка, другая буква)
  function suggest(analysis, input) {
    const q = compileQuery(input)[0];
    if (!q) return [];
    const lev = (a, b) => {
      const d = Array.from({ length: a.length + 1 }, (_, i) => [i]);
      for (let j = 1; j <= b.length; j++) d[0][j] = j;
      for (let i = 1; i <= a.length; i++) for (let j = 1; j <= b.length; j++)
        d[i][j] = Math.min(d[i - 1][j] + 1, d[i][j - 1] + 1, d[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
      return d[a.length][b.length];
    };
    return analysis.teachers
      .map((t) => ({ t, d: lev(norm1(t.name).trim().split(/\s+/)[0], q.sur) }))
      .filter((x) => x.d <= Math.max(2, Math.floor(q.sur.length / 4)))
      .sort((a, b) => a.d - b.d).slice(0, 5).map((x) => x.t.name);
  }

  return { roomList, roomLessons, campusOf, campusLessons, campusCounts, CAMPUS_NAMES, queryKind, findGroups, groupSchedule, describe, shiftNo, shiftTitle, analyzeSheet, selectLessons, suggest, compileQuery, parseRoom, parseTheme, norm1, DOW_NAMES };
});
