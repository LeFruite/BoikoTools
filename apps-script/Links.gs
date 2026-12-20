/* ============================================================
   ПОСИЛАННЯ ДЛЯ УЧНІВ (Матеріали)
   Окремий файл проєкту Apps Script: додайте його поруч із Code.gs (Файли → «+» → Скрипт → назва Links).
   Використовує аркуш «_Матеріали» й додає до нього колонки:
   G — Видно учням (1/0), H — Посилання (порожньо для HTML-сторінок), I — Урок / тема, J — Дата уроку.
   У Code.gs мають бути 3 рядки case "t_lnk_…" у teacherApi_ і рядок if (q.links) у doGet (вони вже додані в Code.template.gs).
   ============================================================ */

function lnkSheet_() {
  var sh = matSheet_();
  if (String(sh.getRange(1, 7).getValue()) !== "Видно учням") {
    sh.getRange(1, 7, 1, 4).setValues([["Видно учням", "Посилання", "Урок / тема", "Дата уроку"]]).setFontWeight("bold");
  }
  return sh;
}
function lnkClean_(s, n) { return String(s == null ? "" : s).replace(/\s+/g, " ").trim().substring(0, n); }
function lnkDate_(s) { s = String(s || "").trim(); return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : ""; }
function lnkUrl_(s) {
  s = String(s || "").trim();
  if (!/^https?:\/\//i.test(s)) return "";
  return s.length > 1500 ? "" : s;
}
function lnkType_(url) {
  var h = ""; try { h = String(url).replace(/^https?:\/\//i, "").split(/[\/?#]/)[0].toLowerCase(); } catch (e) {}
  if (!url) return "page";
  if (/(^|\.)(canva\.com|canva\.link)$/.test(h)) return "canva";
  if (/(^|\.)(youtube\.com|youtu\.be|vimeo\.com)$/.test(h)) return "video";
  if (/(^|\.)(google\.com|docs\.google\.com|drive\.google\.com|forms\.gle)$/.test(h)) return "google";
  return "link";
}
function lnkRead_(r) {
  var url = String(r[7] || "");
  return {
    id: String(r[0]), title: String(r[1]), folder: String(r[2]), updated: String(r[4]), size: +r[5] || 0,
    visible: String(r[6]) === "1", url: url, type: lnkType_(url), lesson: String(r[8] || ""), date: String(r[9] || "")
  };
}

// Для вчителя: усі матеріали (HTML-сторінки та посилання)
function lnkList_() {
  var sh = lnkSheet_(), last = sh.getLastRow(), out = [];
  if (last >= 2) sh.getRange(2, 1, last - 1, 10).getValues().forEach(function (r) { if (r[0]) out.push(lnkRead_(r)); });
  return { ok: true, items: out };
}

// Публічно для учнів: лише те, що вчитель позначив «Видно учням». Файл HTML-сторінки не віддається, лише назва й id.
function lnkPublic_() {
  var items = lnkList_().items.filter(function (i) { return i.visible; }).map(function (i) {
    return { id: i.id, title: i.title, folder: i.folder, type: i.type, url: i.type === "page" ? "" : i.url, lesson: i.lesson, date: i.date, updated: i.updated };
  });
  return { ok: true, items: items };
}

function lnkLinkSave_(p) {
  var url = lnkUrl_(p.url); if (!url) return { error: "Вставте повне посилання, що починається з https://" };
  var title = lnkClean_(p.title, 120) || "Без назви";
  var lock = LockService.getScriptLock(); lock.waitLock(20000);
  try {
    var sh = lnkSheet_(), id = Utilities.getUuid().replace(/-/g, "").substring(0, 8), row = Math.max(2, sh.getLastRow() + 1);
    sh.getRange(row, 1, 1, 10).setNumberFormat("@").setValues([[
      id, title, lnkClean_(p.folder, 40), "", new Date().toISOString(), 0,
      String(p.visible) === "0" ? "0" : "1", url, lnkClean_(p.lesson, 120), lnkDate_(p.date)
    ]]);
    return { ok: true, id: id };
  } finally { lock.releaseLock(); }
}

// Змінити назву, клас, урок, дату, посилання або видимість. Передавайте лише те, що змінюється.
function lnkUpdate_(p) {
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var sh = lnkSheet_(), row = matRow_(sh, p.id); if (row < 0) return { error: "Матеріал не знайдено" };
    sh.getRange(row, 1, 1, 10).setNumberFormat("@");
    if (p.title !== undefined) { var t = lnkClean_(p.title, 120); if (t) sh.getRange(row, 2).setValue(t); }
    if (p.folder !== undefined) sh.getRange(row, 3).setValue(lnkClean_(p.folder, 40));
    if (p.visible !== undefined) sh.getRange(row, 7).setValue(String(p.visible) === "1" ? "1" : "0");
    if (p.url !== undefined && String(sh.getRange(row, 8).getValue())) {
      var u = lnkUrl_(p.url); if (!u) return { error: "Вставте повне посилання, що починається з https://" };
      sh.getRange(row, 8).setValue(u);
    }
    if (p.lesson !== undefined) sh.getRange(row, 9).setValue(lnkClean_(p.lesson, 120));
    if (p.date !== undefined) sh.getRange(row, 10).setValue(lnkDate_(p.date));
    return { ok: true };
  } finally { lock.releaseLock(); }
}
