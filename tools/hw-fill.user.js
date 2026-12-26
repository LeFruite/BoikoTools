// ==UserScript==
// @name         HW: заповнити ДЗ з BoikoTools
// @namespace    https://hw.boiko.com.ua/
// @version      1.0
// @description  Заповнює форму домашнього завдання даними з BoikoTools. Кнопку «Створити» натискаєте ви самі.
// @match        https://hw.boiko.com.ua/*
// @grant        GM_setValue
// @grant        GM_getValue
// @grant        GM_deleteValue
// @grant        unsafeWindow
// ==/UserScript==

(function () {
  'use strict';
  // дані приходять у «#bt=…»; зберігаємо їх на випадок, якщо сайт спершу попросить увійти
  const m = location.hash.match(/^#bt=(.+)$/);
  if (m) {
    try { GM_setValue('bt_hw', { t: Date.now(), d: JSON.parse(decodeURIComponent(m[1])) }); } catch (e) { alert('Не вдалося прочитати дані з BoikoTools.'); }
    history.replaceState(null, '', location.pathname + location.search);
  }
  const saved = GM_getValue('bt_hw', null);
  if (!saved || Date.now() - saved.t > 15 * 60000) return;
  if (!document.getElementById('homework-title')) return;   // ще не сторінка форми

  const d = saved.d, W = unsafeWindow;
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const norm = s => String(s || '').toLowerCase().replace(/[’ʼ`'"«»\s\-–]/g, '');

  function selectByLabel(label) {
    return [...document.querySelectorAll('select')].find(s => {
      const box = s.closest('.form-group') || s.parentElement;
      const l = (s.labels && s.labels[0]) || (box && box.querySelector('label'));
      return l && norm(l.textContent) === norm(label);
    });
  }

  // вибирає варіанти лише за точним збігом назви; повертає те, чого не знайдено
  function choose(label, names) {
    const sel = selectByLabel(label);
    if (!sel) return names;
    const found = [], missing = [];
    names.forEach(n => {
      const o = [...sel.options].find(x => x.value && norm(x.textContent) === norm(n));
      o ? found.push(o) : missing.push(n);
    });
    if (found.length) {
      const fresh = found.filter(o => !o.selected);
      if (fresh.length) {
        if (!sel.multiple) sel.value = fresh[0].value;
        else fresh.forEach(o => { o.selected = true; });
        if (W.jQuery) W.jQuery(sel).trigger('change');
        else sel.dispatchEvent(new Event('change', { bubbles: true }));
      }
    }
    return missing;
  }

  function setText(el, value) {
    if (!el || !value) return;
    el.value = value;
    el.dispatchEvent(new Event('input', { bubbles: true }));
    el.dispatchEvent(new Event('change', { bubbles: true }));
  }

  async function fill() {
    const who = String(d.who || '').split(',').map(s => s.trim()).filter(Boolean);
    const subject = [d.subject].filter(Boolean);
    let noWho = who, noSubject = subject;
    for (let i = 0; i < 30; i++) {   // списки можуть довантажуватися після вибору класу
      noWho = choose(d.kind || 'Класи', who);
      await sleep(500);
      noSubject = choose('Предмет', subject);
      if (!noWho.length && !noSubject.length) break;
    }
    const warn = [];
    if (noWho.length) warn.push((d.kind || 'Класи') + ': не знайдено «' + noWho.join('», «') + '»');
    if (noSubject.length) warn.push('Предмет: не знайдено «' + noSubject[0] + '»');

    setText(document.getElementById('homework-title'), d.title);
    setText(document.getElementById('limit_for_homework'), d.limit);
    ['learn', 'read', 'listen', 'write'].forEach(k => setText(document.querySelector('[name="Homework[' + k + ']"]'), d[k]));

    const dl = document.getElementById('homeworkassign-deadline');
    const p = String(d.deadline || '').split('-').map(Number);
    if (dl && p.length === 3) {
      try { W.jQuery(dl).kvDatepicker('setDate', new W.Date(p[0], p[1] - 1, p[2])); } catch (e) {}
      if (!dl.value) setText(dl, ('0' + p[2]).slice(-2) + '.' + ('0' + p[1]).slice(-2) + '.' + p[0]);
      warn.push('Перевірте термін здачі: ' + dl.value);
    }

    if (d.task) {
      const ed = W.tinymce && (W.tinymce.activeEditor || W.tinymce.editors[0]);
      if (ed) {
        const esc = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
        ed.setContent(d.task.split(/\n/).map(l => '<p>' + (esc(l) || '&nbsp;') + '</p>').join(''));
        ed.save();
      } else warn.push('Текст завдання не вставлено (редактор не знайдено)');
    }

    GM_deleteValue('bt_hw');
    alert('Форму заповнено. Перевірте її та натисніть «Створити».' + (warn.length ? '\n\n' + warn.join('\n') : ''));
  }

  if (document.readyState === 'complete') setTimeout(fill, 800);
  else window.addEventListener('load', () => setTimeout(fill, 800));
})();
