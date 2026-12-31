/* Запам'ятовування пристрою: після входу з піном сервер видає окремий ключ пристрою з терміном дії.
   Пін на пристрої не зберігається. Підключати одразу після config.js. */
(function () {
  'use strict';
  var KEY = 'device_key', PREF = 'device_days';
  var CHOICES = [[0, 'не запам\'ятовувати'], [1, 'на 1 день'], [7, 'на 7 днів'], [30, 'на 30 днів'], [365, 'на рік (мій пристрій)']];
  var realFetch = window.fetch.bind(window);
  function get(s, k) { try { return s.getItem(k); } catch (e) { return null; } }
  function set(s, k, v) { try { if (v === null) s.removeItem(k); else s.setItem(k, v); } catch (e) {} }
  function load() { try { return JSON.parse(get(localStorage, KEY) || 'null'); } catch (e) { return null; } }
  function days() { return parseInt(get(localStorage, PREF), 10) || 0; }

  // відновлюємо вхід, якщо ключ пристрою ще дійсний і належить саме цьому серверу
  var saved = load();
  if (saved && !(saved.exp > Date.now())) { set(localStorage, KEY, null); saved = null; }
  if (saved && saved.url === window.SCRIPT_URL && !get(sessionStorage, 'pin')) set(sessionStorage, 'pin', saved.token);

  function post(url, data) { return realFetch(url, { method: 'POST', body: new URLSearchParams(data) }).then(function (r) { return r.json(); }); }

  window.fetch = function (url, opt) {
    var b = opt && opt.body;
    var p = realFetch(url, opt);
    if (!(b instanceof URLSearchParams) || !b.get('pin')) return p;
    var pin = b.get('pin'), action = b.get('action');
    p.then(function (r) { return r.clone().json(); }).then(function (j) {
      var cur = load();
      if (j.error === 'pin') { if (cur && cur.token === pin) set(localStorage, KEY, null); return; }
      if (action !== 't_auth' || !j.ok || pin.indexOf('dev_') === 0 || !days()) return;
      return post(url, { action: 't_dev_add', pin: pin, days: days() }).then(function (d) {
        if (!d.token) return note('Пристрій не запам\'ятано: ' + (d.error || 'сервер не видав ключ'), true);
        set(localStorage, KEY, JSON.stringify({ token: d.token, exp: d.exp, url: String(url) }));
        if ((load() || {}).token !== d.token) return note('Пристрій не запам\'ятано: браузер не дозволяє зберігати дані (приватний режим?)', true);
        note('Пристрій запам\'ятано до ' + new Date(d.exp).toLocaleDateString('uk-UA'));
      }, function () { note('Пристрій не запам\'ятано: немає відповіді сервера', true); });
    }).catch(function () {});
    return p;
  };

  // коротке повідомлення внизу екрана: чи вдалося запам'ятати пристрій
  function note(text, bad) {
    var d = document.createElement('div'); d.setAttribute('role', 'status'); d.textContent = text;
    d.style.cssText = 'position:fixed;left:16px;right:16px;bottom:16px;z-index:99999;padding:12px 16px;border-radius:10px;text-align:center;color:#fff;font:16px sans-serif;background:' + (bad ? '#b3261e' : '#1b6e3c');
    document.body.appendChild(d); setTimeout(function () { d.remove(); }, bad ? 9000 : 3000);
  }

  window.forgetDevice = function (all) {
    var cur = load(), pin = get(sessionStorage, 'pin') || (cur && cur.token);
    set(localStorage, KEY, null); set(localStorage, PREF, null); set(sessionStorage, 'pin', null);
    if (!cur && !all) return Promise.resolve();
    return post((cur && cur.url) || window.SCRIPT_URL, { action: 't_dev_del', pin: pin || '', token: (cur && cur.token) || '', all: all ? '1' : '' })
      .then(function (j) { if (j.error) throw new Error(j.error === 'pin' ? 'Увійдіть із піном і повторіть' : j.error); });
  };

  // вибір терміну під кожним полем піна
  function decorate() {
    var list = document.querySelectorAll('input[type="password"]');
    for (var i = 0; i < list.length; i++) {
      var inp = list[i];
      if (inp.dataset.dev || inp.autocomplete === 'new-password' || !(/^(pin|pin2|spin)$/.test(inp.id) || /Пін/.test(inp.getAttribute('aria-label') || ''))) continue;
      inp.dataset.dev = '1';
      var sel = document.createElement('select');
      sel.setAttribute('aria-label', 'Запам\'ятати цей пристрій');
      sel.style.cssText = 'display:block;width:100%;margin-top:8px;min-height:40px;font:inherit;border-radius:8px;border:1px solid #c9d3da;background:#fff;color:#12202a;padding:6px';
      CHOICES.forEach(function (c) { sel.add(new Option(c[0] ? 'Запам\'ятати ' + c[1] : 'Не запам\'ятовувати пристрій', c[0])); });
      sel.value = String(days());
      sel.onchange = function () { set(localStorage, PREF, this.value); };
      var host = inp.parentNode.classList.contains('pinbox') ? inp.parentNode : inp;
      host.parentNode.insertBefore(sel, host.nextSibling);
    }
  }
  // кнопки «забути» на головній сторінці
  function footer() {
    if (!/home\.html$/.test(location.pathname) || !load() || document.getElementById('dev-bar')) return;
    var bar = document.createElement('div'); bar.id = 'dev-bar';
    bar.style.cssText = 'display:flex;gap:8px;flex-wrap:wrap;justify-content:center;padding:20px';
    [['Забути цей пристрій', false], ['Вийти на всіх пристроях', true]].forEach(function (x) {
      var btn = document.createElement('button'); btn.type = 'button'; btn.className = 'btn ghost'; btn.textContent = x[0];
      btn.onclick = function () { if (confirm(x[0] + '?')) window.forgetDevice(x[1]).then(function () { location.reload(); }, function (e) { alert(e.message); }); };
      bar.appendChild(btn);
    });
    document.body.appendChild(bar);
  }
  function start() { decorate(); footer(); new MutationObserver(decorate).observe(document.body, { childList: true, subtree: true }); }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start); else start();
})();
