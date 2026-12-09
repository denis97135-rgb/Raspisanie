/* app.js — интерфейс: загрузка файла, выбор преподавателя, предпросмотр, скачивание. */
(function () {
  'use strict';
  const $ = (id) => document.getElementById(id);
  const el = { drop: $('drop'), file: $('file'), title: $('dropTitle'), sub: $('dropSub'), err: $('fileErr'),
    sheetRow: $('sheetRow'), sheet: $('sheet'), step2: $('step2'), step3: $('step3'), who: $('who'),
    list: $('teachers'), clear: $('clear'), summary: $('summary'), suggest: $('suggest'),
    preview: $('preview'), dl: $('download'), allWrap: $('allWrap'), all: $('allGroups') };
  const mode = () => document.querySelector('input[name=mode]:checked').value;

  const KEY = 'raspisanie.who';
  const store = {
    get() { try { return localStorage.getItem(KEY) || ''; } catch (e) { return ''; } },
    set(v) { try { v ? localStorage.setItem(KEY, v) : localStorage.removeItem(KEY); } catch (e) { /* без хранилища тоже работает */ } },
  };

  let analyses = [];   // [{ws-name, analysis}]
  let current = null;  // выбранный анализ
  let found = [];
  let groupRows = [];      // пары преподавателя
  let fileLabel = '';

  function showError(msg) { el.err.textContent = msg; el.err.hidden = !msg; }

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

      fileLabel = file.name.replace(/\.xlsx$/i, '');
      el.title.textContent = 'Загружено: ' + file.name;
      el.sub.textContent = 'Чтобы заменить, перетащите другой файл или нажмите сюда.';
      el.drop.classList.add('done');

      el.sheet.innerHTML = '';
      analyses.forEach((a, i) => el.sheet.add(new Option(a.sheetName, i)));
      el.sheetRow.hidden = analyses.length < 2;
      el.step2.hidden = false;
      pickSheet(0);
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

  function pickSheet(i) {
    current = analyses[i];
    el.list.innerHTML = '';
    current.teachers.forEach((t) => el.list.appendChild(new Option(t.name)));
  }

  function refresh() {
    if (!current) return;
    const q = el.who.value.trim();
    el.clear.hidden = !q;
    el.suggest.hidden = true;
    if (!q) { el.step3.hidden = true; return; }
    el.step3.hidden = false;
    found = ScheduleCore.selectLessons(current, q);
    el.dl.disabled = !found.length;
    el.preview.innerHTML = '';

    if (!found.length) {
      el.summary.className = 'msg err';
      el.summary.textContent = 'Пар для «' + q + '» не найдено.';
      const s = ScheduleCore.suggest(current, q);
      if (s.length) {
        el.suggest.hidden = false;
        el.suggest.textContent = 'Возможно, вы имели в виду: ' + s.join(', ');
      }
      return;
    }
    const groups = new Set();
    found.forEach((l) => l.groups.forEach((g) => groups.add(g)));
    el.summary.className = 'msg ok';
    el.summary.textContent = 'Найдено пар: ' + found.length + ' · групп: ' + groups.size;
    el.allWrap.hidden = mode() !== 'groups';
    if (mode() === 'groups') {
      groupRows = ScheduleCore.groupLessons(current, q, !el.all.checked);
      el.preview.appendChild(renderGroups(current, groupRows));
    } else {
      groupRows = [];
      el.preview.appendChild(renderGrid(current, found));
    }
  }

  const SHORT = ['Пн', 'Вт', 'Ср', 'Чт', 'Пт', 'Сб', 'Вс'];
  function renderGroups(a, rows) {
    const t = document.createElement('table');
    t.className = 'grid by-group';
    const hr = t.createTHead().insertRow();
    ['День', 'Смена', 'Пара', 'Предмет', 'Каб.', 'Преподаватель'].forEach((h) => { hr.appendChild(document.createElement('th')).textContent = h; });
    const body = t.createTBody();
    let cur = null;
    rows.forEach((l) => {
      if (l.group !== cur) {
        cur = l.group;
        const c = body.insertRow().insertCell();
        c.colSpan = 6; c.className = 'band'; c.textContent = 'Группа ' + cur;
      }
      const tr = body.insertRow();
      if (l.mine) tr.className = 'mine';
      const d = a.days.find((x) => x.dow === l.dow) || {};
      const slot = l.from === l.to ? l.from : l.from + '–' + l.to;
      const cells = [SHORT[l.dow] + (d.date ? ' ' + d.date : ''), l.shiftNo ? l.shiftNo + ' (' + l.shift + ')' : '', slot, (l.mine ? '● ' : '') + l.subject, l.room, l.teacher || (/^ПП/i.test(l.subject) ? 'практика' : '—')];
      cells.forEach((v, i) => {
        const td = tr.insertCell();
        td.textContent = v;
        if (i !== 3 && i !== 5) td.className = 'c';
        if (l.fill) { td.style.background = '#' + l.fill; td.classList.add('tint'); }
      });
    });
    return t;
  }

  // --- предпросмотр: та же сетка, что в Excel ---
  function renderGrid(a, lessons) {
    const t = document.createElement('table');
    t.className = 'grid';
    const head = t.createTHead().insertRow();
    head.appendChild(document.createElement('th')).textContent = 'Пара';
    a.days.forEach((d) => {
      const th = head.appendChild(document.createElement('th'));
      th.textContent = d.name;
      if (d.date) { const s = document.createElement('small'); s.textContent = d.date; th.appendChild(s); }
    });
    const body = t.createTBody();
    const nos = [...new Set(lessons.map((l) => l.shiftNo))].sort((x, y) => x - y);
    for (const no of nos) {
    const inShift = lessons.filter((l) => l.shiftNo === no);
    const time = (inShift.find((l) => l.shift) || {}).shift || '';
    const bt = body.insertRow().insertCell();
    bt.colSpan = a.days.length + 1; bt.className = 'band';
    bt.textContent = ScheduleCore.shiftTitle(no, time);
    const lastSlot = Math.max(...inShift.map((l) => l.to));
    for (let s = 1; s <= lastSlot; s++) {
      const tr = body.insertRow();
      const th = tr.appendChild(document.createElement('th'));
      th.className = 'slot'; th.textContent = s;
      a.days.forEach((d) => {
        const td = tr.insertCell();
        const here = inShift.filter((l) => l.dow === d.dow && l.from <= s && l.to >= s);
        if (!here.length) { td.className = 'empty'; return; }
        here.forEach((l) => {
          // у каждого занятия своя заливка — цвет относится именно к нему
          const box = document.createElement('div');
          box.className = 'lesson';
          const g = document.createElement('span'); g.className = 'g'; g.textContent = l.groups.join(' + ');
          box.appendChild(g);
          box.appendChild(document.createElement('br'));
          box.appendChild(document.createTextNode(l.subject));
          if (l.room) { const r = document.createElement('span'); r.className = 'r'; r.textContent = 'каб. ' + l.room; box.appendChild(r); }
          if (l.fill) { box.style.background = '#' + l.fill; box.classList.add('tint'); }
          td.appendChild(box);
        });
      });
    }
    }
    return t;
  }

  async function download() {
    if (!found.length) return;
    const q = el.who.value.trim();
    const wb = ScheduleExport.buildWorkbook(ExcelJS, current, found, q, { mode: mode(), groupRows });
    const buf = await wb.xlsx.writeBuffer();
    const who = ScheduleExport.safeFileName(q.split(/[;,]/)[0]) || 'мои пары';
    const name = ScheduleExport.safeFileName('Расписание ' + who + ' ' + current.sheetName) + '.xlsx';
    const url = URL.createObjectURL(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
    const a = document.createElement('a');
    a.href = url; a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 2000);
    store.set(q);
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
  document.querySelectorAll('input[name=mode]').forEach((r) => r.addEventListener('change', refresh));
  el.all.addEventListener('change', refresh);
  el.clear.addEventListener('click', () => { el.who.value = ''; store.set(''); refresh(); el.who.focus(); });
  el.dl.addEventListener('click', download);
})();
