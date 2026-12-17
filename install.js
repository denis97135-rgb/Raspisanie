/* install.js — на телефоне предлагает установить сайт как приложение, если оно ещё не установлено. */
(function () {
  'use strict';
  const $ = (id) => document.getElementById(id);
  const KEY_HIDE = 'raspisanie.installHideUntil';
  const KEY_DONE = 'raspisanie.installed';
  const ls = {
    get(k) { try { return localStorage.getItem(k); } catch (e) { return null; } },
    set(k, v) { try { localStorage.setItem(k, v); } catch (e) { /* без хранилища тоже работает */ } },
  };

  // Service worker: нужен и для установки, и для работы без сети
  if ('serviceWorker' in navigator && /^https?:$/.test(location.protocol)) {
    window.addEventListener('load', () => navigator.serviceWorker.register('sw.js').catch(() => {}));
  }

  const ua = navigator.userAgent || '';
  const isIOS = /iPhone|iPad|iPod/.test(ua) || (/Macintosh/.test(ua) && navigator.maxTouchPoints > 1);
  const isAndroid = /Android/.test(ua);
  const isPhone = isIOS || isAndroid;
  // Открыто с иконки на главном экране — значит, приложение уже установлено
  const standalone = (window.matchMedia && matchMedia('(display-mode: standalone)').matches) || navigator.standalone === true;
  if (standalone) { ls.set(KEY_DONE, '1'); return; }
  if (!isPhone) return;

  const banner = $('install'), text = $('installText'), steps = $('installSteps'), go = $('installGo'), later = $('installLater'), again = $('installAgain');
  if (!banner) return;
  let deferred = null;

  const hidden = () => Number(ls.get(KEY_HIDE) || 0) > Date.now();
  const hide = (days) => {
    if (days) ls.set(KEY_HIDE, String(Date.now() + days * 864e5));
    banner.hidden = true;
    if (again) again.hidden = false;
  };

  function show() {
    if (ls.get(KEY_DONE) === '1' && !deferred) return; // уже ставили на этот телефон
    banner.hidden = false;
    if (again) again.hidden = true;
    if (deferred) {
      text.textContent = 'Установите приложение на телефон: значок на главном экране, быстрый запуск и работа без интернета.';
      steps.hidden = true; go.hidden = false;
    } else if (isIOS) {
      text.textContent = 'Установите приложение на iPhone:';
      steps.innerHTML = '<li>Нажмите «Поделиться» <b>⬆︎</b> внизу (или вверху) экрана Safari.</li><li>Выберите «На экран «Домой»».</li><li>Нажмите «Добавить».</li>';
      steps.hidden = false; go.hidden = true;
    } else {
      text.textContent = 'Установите приложение на телефон:';
      steps.innerHTML = '<li>Откройте меню браузера <b>⋮</b>.</li><li>Выберите «Установить приложение» или «Добавить на главный экран».</li>';
      steps.hidden = false; go.hidden = true;
    }
  }

  window.addEventListener('beforeinstallprompt', (e) => {
    e.preventDefault();
    deferred = e;
    if (!hidden()) show();
  });
  window.addEventListener('appinstalled', () => { ls.set(KEY_DONE, '1'); deferred = null; banner.hidden = true; if (again) again.hidden = true; });

  go.addEventListener('click', async () => {
    if (!deferred) return;
    deferred.prompt();
    const choice = await deferred.userChoice.catch(() => null);
    deferred = null;
    if (choice && choice.outcome === 'accepted') { ls.set(KEY_DONE, '1'); banner.hidden = true; }
    else hide(3);
  });
  later.addEventListener('click', () => hide(7));
  if (again) again.addEventListener('click', () => { ls.set(KEY_HIDE, '0'); ls.set(KEY_DONE, ''); show(); });

  // Если установка по кнопке недоступна (iPhone, Firefox), через секунду показываем инструкцию
  setTimeout(() => {
    if (banner.hidden && !deferred && !hidden() && ls.get(KEY_DONE) !== '1') show();
    else if (hidden() && again) again.hidden = false;
  }, 1200);
})();
