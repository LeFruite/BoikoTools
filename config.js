// Адреса вашого Apps Script (Deploy → Manage deployments → Web app URL, закінчується на /exec).
// Вносити її сюди НЕ ОБОВ'ЯЗКОВО: відкрийте start.html на сайті — він перевірить адресу й запам'ятає її.
// Посилання для учнів, які створює кабінет вчителя, самі містять потрібну адресу.
// Адреса реєстру пін-кодів (Registry.gs, розгортає власник сайту). З нею вчитель входить у кабінет лише за пін-кодом.
window.REGISTRY_URL = "https://script.google.com/macros/s/AKfycbw3fonVZ-1bbboMZqkEVwi4fmJvImY01c2y5zqDm7o8JSZH30vHsvskmTvgDlLq1v1xLw/exec";
(function () {
  var own = "";   // лише для особистого сайту одного вчителя; для спільного сайту ЗАЛИШАЙТЕ порожнім
  var host = "";  // домен особистого сайту, наприклад "ім'я.github.io" (необов'язково)
  var url = "", fromStorage = false;
  try { if (own && host && location.hostname.toLowerCase() === host.toLowerCase()) url = own; } catch (e) {}
  if (!url) {
    try {
      var full = function (v) {   // приймаємо лише ID розгортання або адресу Google Apps Script
        if (/^[A-Za-z0-9_\-]{20,}$/.test(v)) return "https://script.google.com/macros/s/" + v + "/exec";
        return /^https:\/\/script\.google\.com\/(macros|a\/macros\/[^\/?#]+)\/s\/[A-Za-z0-9_\-]+\/exec$/.test(v) ? v : "";
      };
      var q = new URLSearchParams(location.search).get("api");
      var old = full(localStorage.getItem("script_api") || "");
      if (q && full(q) && full(q) !== old &&
          (!old || confirm("Посилання веде на ІНШИЙ сервер. Підключитися до нього?\nЯкщо ви цього не чекали — натисніть «Скасувати»."))) {
        localStorage.setItem("script_api", q);
        sessionStorage.removeItem("pin");
      }
      var v = localStorage.getItem("script_api") || "";
      if (full(v)) { url = full(v); fromStorage = true; window.SCRIPT_API_ID = v; }
    } catch (e) {}
  }
  window.SCRIPT_URL = url; window.SCRIPT_FROM_STORAGE = fromStorage;
})();
