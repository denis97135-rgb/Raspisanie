/* app.js — интерфейс: загрузка файла, запрос (фамилия или группа), предпросмотр, скачивание. */
(function () {
  'use strict';
  const $ = (id) => document.getElementById(id);
  const el = { drop: $('drop'), file: $('file'), title: $('dropTitle'), sub: $('dropSub'), err: $('fileErr'),
    sheetRow: $('sheetRow'), sheet: $('sheet'), step2: $('step2'), step3: $('step3'), who: $('who'),
    list: $('teachers'), clear: $('clear'), summary: $('summary'), suggest: $('suggest'),
    preview: $('preview'), dl: $('download'), dlHint: $('dlHint'),
    queryRow: $('queryRow'), queryHint: $('queryHint'), campusRow: $('campusRow'), roomRow: $('roomRow'), roomIn: $('roomIn'), rooms: $('rooms') };
  const view = () => document.querySelector('input[name=view]:checked').value;
  const campus = () => document.querySelector('input[name=campus]:checked').value;

  const KEY = 'raspisanie.who';
  const store = {
    get() { try { return localStorage.getItem(KEY) || ''; } catch (e) { return ''; } },
    set(v) { try { v ? localStorage.setItem(KEY, v) : localStorage.removeItem(KEY); } catch (e) { /* без хранилища тоже работает */ } },
  };

  let analyses = [];
  let current = null;
  let result = null; // { kind: 'teacher'|'group', lessons | groups }

  const showError = (msg) => { el.err.textContent = msg; el.err.hidden = !msg; };

  async function loadFile(file) {
    showError('');
    if (!file) return;
    if (!/\.xlsx$/i.test(file.name)) { showError('Нужен файл в формате .xlsx (Excel). Если у вас .xls — пересохраните как .xlsx.'); return; }
    el.title.textContent = 'Читаю «' + file.name + '»…';
    try {
      if (typeof ExcelJS === 'undefined') throw new Error('Не загрузилась библиотека ExcelJS. Проверьте, что в репозитории есть папка vendor с файлом exceljs.min.js, или подключение к интернету.');
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(await file.arrayBuffer());
      const theme = wb._themes && wb._themes.theme1;
      analyses = [];
      wb.worksheets.forEach((ws) => {
        const a = ScheduleCore.analyzeSheet(ws, theme);
        if (a && a.lessons.length) analyses.push(a);
      });
      if (!analyses.length) throw new Error('В файле не нашлось расписания: ждём строки вида «Пн 7.12» и названия групп над ними.');

      el.title.textContent = 'Загружено: ' + file.name;
      el.sub.textContent = 'Чтобы заменить, перетащите другой файл или нажмите сюда.';
      el.drop.classList.add('done');
      el.sheet.innerHTML = '';
      analyses.forEach((a, i) => el.sheet.add(new Option(a.sheetName, i)));
      el.sheetRow.hidden = analyses.length < 2;
      el.step2.hidden = false;
      pickSheet(0);
      showCountsOnly();
      if (!el.who.value) el.who.value = store.get();
      el.who.focus({ preventScroll: true });
      refresh();
    } catch (e) {
      console.error(e);
      el.title.textContent = 'Перетащите .xlsx сюда или нажмите, чтобы выбрать';
      el.sub.textContent = 'Файл не уходит с вашего компьютера — всё считается прямо в браузере.';
      el.drop.classList.remove('done');
      el.step2.hidden = el.step3.hidden = true;
      showError(e.message || 'Не удалось прочитать файл.');
    }
  }

  function showCountsOnly() {
    const n = ScheduleCore.campusCounts(current);
    $('cntA').textContent = n.A; $('cntB').textContent = n.B; $('cntOnline').textContent = n.online;
  }

  function pickSheet(i) {
    current = analyses[i];
    el.list.innerHTML = '';
    current.teachers.forEach((t) => el.list.appendChild(new Option(t.name)));
    current.groups.forEach((g) => el.list.appendChild(new Option(g.name)));
    current.rooms = ScheduleCore.roomList(current);
    el.rooms.innerHTML = '';
    current.rooms.forEach((r) => el.rooms.appendChild(new Option(r.room)));
  }

  function refresh() {
    if (!current) return;
    const q = el.who.value.trim();
    const isCampus = view() === 'campus', isRoom = view() === 'room';
    el.queryRow.hidden = el.queryHint.hidden = isCampus || isRoom;
    el.campusRow.hidden = !isCampus;
    el.roomRow.hidden = !isRoom;
    el.clear.hidden = !q;
    el.suggest.hidden = true;
    el.preview.innerHTML = '';
    result = null;
    el.dl.disabled = true;
    if (isCampus) return showCampus();
    if (isRoom) return showRoom();
    if (!q) { el.step3.hidden = true; return; }
    el.step3.hidden = false;

    if (ScheduleCore.queryKind(q) === 'group') {
      const groups = ScheduleCore.groupSchedule(current, q);
      if (!groups.length) return notFound(q, 'Группа «' + q + '» не найдена.', current.groups.map((g) => g.name).filter((n) => n[0] === q[0].toUpperCase()).slice(0, 12));
      result = { kind: 'group', groups };
      const total = groups.reduce((n, g) => n + g.lessons.length, 0);
      el.summary.className = 'msg ok';
      el.summary.textContent = (groups.length === 1 ? 'Группа ' + groups[0].group : 'Групп: ' + groups.length) + ' · записей в расписании: ' + total;
      el.dlHint.textContent = 'Для студентов: предметы, кабинеты и преподаватели. По листу на группу.';
      groups.forEach((g) => {
        const h = document.createElement('div'); h.className = 'grp'; h.textContent = 'Группа ' + g.group;
        el.preview.appendChild(h);
        el.preview.appendChild(renderDays(current, g.lessons, 'group'));
      });
    } else {
      const lessons = ScheduleCore.selectLessons(current, q);
      if (!lessons.length) return notFound(q, 'Пар для «' + q + '» не найдено.', ScheduleCore.suggest(current, q));
      result = { kind: 'teacher', lessons };
      const groups = new Set();
      lessons.forEach((l) => l.groups.forEach((g) => groups.add(g)));
      el.summary.className = 'msg ok';
      el.summary.textContent = 'Найдено пар: ' + lessons.length + ' · групп: ' + groups.size;
      el.dlHint.textContent = 'Листы: «Расписание» (дни по строкам, как в оригинале) и «Список» (с фильтрами).';
      el.preview.appendChild(renderDays(current, lessons, 'teacher'));
    }
    el.dl.disabled = false;
  }

  function showCampus() {
    const n = ScheduleCore.campusCounts(current);
    $('cntA').textContent = n.A; $('cntB').textContent = n.B; $('cntOnline').textContent = n.online;
    const c = campus();
    const lessons = ScheduleCore.campusLessons(current, c);
    el.step3.hidden = false;
    result = { kind: 'campus', campus: c, lessons };
    el.summary.className = lessons.length ? 'msg ok' : 'msg err';
    el.summary.textContent = ScheduleCore.CAMPUS_NAMES[c] + ': ' + (lessons.length ? 'пар в неделю — ' + lessons.length : 'пар не найдено');
    el.dlHint.textContent = 'Таблица с фильтрами: день, смена, пара, группа, предмет, кабинет, преподаватель.';
    el.preview.appendChild(renderDays(current, lessons, 'campus'));
    el.dl.disabled = !lessons.length;
  }

  function showRoom() {
    const q = el.roomIn.value.trim();
    el.step3.hidden = !q;
    if (!q) return;
    const lessons = ScheduleCore.roomLessons(current, q);
    if (!lessons.length) return notFound(q, 'В кабинете «' + q + '» пар не найдено.', current.rooms.map((r) => r.room).filter((r) => r.startsWith(q.toLowerCase())).slice(0, 12));
    result = { kind: 'room', room: q, lessons };
    el.summary.className = 'msg ok';
    el.summary.textContent = 'Кабинет ' + q + ': пар в неделю — ' + lessons.length;
    el.dlHint.textContent = 'Таблица с фильтрами: день, смена, пара, группа, предмет, преподаватель, место.';
    el.preview.appendChild(renderDays(current, lessons, 'room'));
    el.dl.disabled = false;
  }

  function notFound(q, msg, hints) {
    el.summary.className = 'msg err';
    el.summary.textContent = msg;
    if (hints && hints.length) { el.suggest.hidden = false; el.suggest.textContent = 'Возможно: ' + hints.join(', '); }
  }

  // --- предпросмотр: карточки по дням (удобно и на телефоне) ---
  function renderDays(a, lessons, kind) {
    const wrap = document.createElement('div');
    wrap.className = 'days';
    a.days.forEach((d) => {
      const day = document.createElement('section');
      day.className = 'day';
      const h = document.createElement('h3');
      h.textContent = d.name;
      if (d.date) { const s = document.createElement('span'); s.textContent = d.date; h.appendChild(s); }
      day.appendChild(h);
      const mine = lessons.filter((l) => l.dow === d.dow);
      if (!mine.length) {
        const n = document.createElement('div'); n.className = 'none'; n.textContent = 'нет пар';
        day.appendChild(n);
      }
      [...new Set(mine.map((l) => l.shiftNo))].sort((x, y) => x - y).forEach((no) => {
        const inShift = mine.filter((l) => l.shiftNo === no);
        const time = (inShift.find((l) => l.shift) || {}).shift || '';
        const sh = document.createElement('div'); sh.className = 'shift';
        sh.textContent = ScheduleCore.shiftTitle(no, time);
        day.appendChild(sh);
        inShift.slice().sort((x, y) => x.from - y.from).forEach((l) => day.appendChild(lessonRow(l, kind)));
      });
      wrap.appendChild(day);
    });
    return wrap;
  }

  function lessonRow(l, kind) {
    const row = document.createElement('div');
    row.className = 'les';
    const no = document.createElement('div'); no.className = 'no';
    no.textContent = l.from === l.to ? l.from : l.from + '–' + l.to;
    const body = document.createElement('div'); body.className = 'body';
    const add = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; e.textContent = text; body.appendChild(e); };
    if (kind === 'teacher' || kind === 'campus' || kind === 'room') {
      add('b', '', l.groups.join(' + '));
      add('span', '', l.subject);
    } else {
      add('b', '', l.subject);
    }
    if (l.room && kind !== 'room') add('span', 'r', ' · каб. ' + l.room);
    if (kind === 'group' || kind === 'campus' || kind === 'room') {
      const t = l.teacher || (/^ПП/i.test(l.subject) ? 'практика' : '');
      if (t) add('div', 'tch', t);
    }
    if (kind !== 'campus' && l.campus && (l.campus !== 'A' || kind === 'room')) add('span', 'badge', ScheduleCore.CAMPUS_NAMES[l.campus]);
    row.append(no, body);
    if (l.fill) { row.classList.add('tint'); row.style.setProperty('--fill', '#' + l.fill); }
    return row;
  }

  async function download() {
    if (!result) return;
    const q = el.who.value.trim();
    let wb, name;
    if (result.kind === 'room') {
      wb = ScheduleExport.buildCampusWorkbook(ExcelJS, current, result.lessons, 'Кабинет ' + result.room);
      name = 'Кабинет ' + result.room + ' ' + current.sheetName;
    } else if (result.kind === 'campus') {
      const cn = ScheduleCore.CAMPUS_NAMES[result.campus];
      wb = ScheduleExport.buildCampusWorkbook(ExcelJS, current, result.lessons, cn);
      name = cn + ' ' + current.sheetName;
    } else if (result.kind === 'group') {
      wb = ScheduleExport.buildGroupsWorkbook(ExcelJS, current, result.groups);
      const who = result.groups.length === 1 ? result.groups[0].group : 'группы';
      name = 'Расписание ' + who + ' ' + current.sheetName;
    } else {
      wb = ScheduleExport.buildTeacherWorkbook(ExcelJS, current, result.lessons, q);
      name = 'Расписание ' + q.split(/[;,]/)[0] + ' ' + current.sheetName;
    }
    const buf = await wb.xlsx.writeBuffer();
    const url = URL.createObjectURL(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    const a = document.createElement('a');
    a.href = url; a.download = (ScheduleExport.safeFileName(name) || 'Расписание') + '.xlsx';
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 2000);
    if (result.kind === 'teacher' || result.kind === 'group') store.set(q);
  }

  // --- события ---
  el.drop.addEventListener('click', () => el.file.click());
  el.drop.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); el.file.click(); } });
  el.file.addEventListener('change', () => { loadFile(el.file.files[0]); el.file.value = ''; });
  ['dragenter', 'dragover'].forEach((ev) => el.drop.addEventListener(ev, (e) => { e.preventDefault(); el.drop.classList.add('over'); }));
  ['dragleave', 'drop'].forEach((ev) => el.drop.addEventListener(ev, (e) => { e.preventDefault(); el.drop.classList.remove('over'); }));
  el.drop.addEventListener('drop', (e) => loadFile(e.dataTransfer.files[0]));
  window.addEventListener('dragover', (e) => e.preventDefault());
  window.addEventListener('drop', (e) => e.preventDefault());

  el.sheet.addEventListener('change', () => { pickSheet(+el.sheet.value); refresh(); });
  el.who.addEventListener('input', refresh);
  el.roomIn.addEventListener('input', refresh);
  document.querySelectorAll('input[name=view],input[name=campus]').forEach((r) => r.addEventListener('change', refresh));
  el.clear.addEventListener('click', () => { el.who.value = ''; store.set(''); refresh(); el.who.focus(); });
  el.dl.addEventListener('click', download);
})();
