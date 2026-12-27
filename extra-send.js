/* Кнопка «В Extra»: обираєте категорію, клас і дату — відкривається extra.boiko.com.ua, а скрипт у Tampermonkey заповнює оцінки. */
(function () {
  'use strict';
  var TYPES = ['урок', 'Дом. завдання', 'С\\Р', 'Відпрацювання'];
  var page = location.pathname.split('/').pop();

  function open() {
    var d = new Date(), pad = function (n) { return (n < 10 ? '0' : '') + n; };
    var dateEl = document.getElementById('date'), clsEl = document.getElementById('cls');
    var date = (dateEl && dateEl.value) || d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
    var grade = ((clsEl && clsEl.value || '').match(/^\d+/) || ['6'])[0];
    var type = page === 'makeup.html' ? 'Відпрацювання' : 'урок';

    var box = document.createElement('div');
    box.style.cssText = 'position:fixed;inset:0;z-index:1000;background:rgba(0,0,0,.45);display:flex;align-items:center;justify-content:center;padding:16px';
    var st = 'width:100%;margin:4px 0 12px;padding:10px;min-height:44px;border:1.5px solid #d2dadd;border-radius:10px;font:inherit;background:#fff;color:#12202a';
    var opts = function (list, cur) { return list.map(function (x) { return '<option value="' + x[0] + '"' + (x[0] === cur ? ' selected' : '') + '>' + x[1] + '</option>'; }).join(''); };
    box.innerHTML = '<form style="background:#fff;color:#12202a;border-radius:14px;padding:18px;width:100%;max-width:340px;font:16px system-ui,sans-serif">' +
      '<b>Виставити в Extra</b><br><br>Категорія<select name="type" style="' + st + '">' + opts(TYPES.map(function (t) { return [t, t]; }), type) + '</select>' +
      'Клас<select name="grade" style="' + st + '">' + opts(['6', '7', '8', '9'].map(function (g) { return [g, g + ' клас']; }), grade) + '</select>' +
      'Дата<input name="date" type="date" required value="' + date + '" style="' + st + '">' +
      '<button style="' + st + ';background:#1b4fd8;color:#fff;font-weight:700;cursor:pointer">📤 Відкрити й заповнити</button>' +
      '<button type="button" data-x style="' + st + ';margin:0;cursor:pointer">Закрити</button></form>';
    box.addEventListener('click', function (e) { if (e.target === box || e.target.hasAttribute('data-x')) box.remove(); });
    box.querySelector('form').addEventListener('submit', function (e) {
      e.preventDefault();
      var f = e.target, data = { type: f.elements.type.value, grade: f.elements.grade.value, date: f.elements.date.value };
      window.open('https://extra.boiko.com.ua/marks/enter-group#bt=' + encodeURIComponent(JSON.stringify(data)), '_blank');
      box.remove();
    });
    document.body.appendChild(box);
  }

  var b = document.createElement('button');
  b.type = 'button'; b.textContent = '📤 В Extra';
  b.style.cssText = 'position:fixed;left:14px;bottom:14px;z-index:900;height:48px;padding:0 20px;border-radius:24px;border:0;background:#15803d;color:#fff;font:700 16px system-ui,sans-serif;box-shadow:0 3px 12px rgba(0,0,0,.35);cursor:pointer';
  b.addEventListener('click', open);
  document.body.appendChild(b);
})();
