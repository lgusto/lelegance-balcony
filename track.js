/* Activity log: sends page visits and wizard events to the Google Sheet behind
   LOG_URL (the Apps Script web app in apps-script/Code.gs). With LOG_URL empty
   nothing is sent. Nothing is sent from a local preview either. */
(function () {
  var LOG_URL = '';   // the web app address ending in /exec

  var local = /^(localhost|127\.0\.0\.1|\[::1\])$/.test(location.hostname) || location.protocol === 'file:';
  var test = window.LE_LOG_URL_TEST;   // set by a local test page only
  var url = test || (local ? '' : LOG_URL);
  window.LE_LOG_URL = test || LOG_URL;

  function visitor() {   // a random id kept in this browser, to tell new visitors from returning ones
    try {
      var v = localStorage.getItem('le_visitor');
      if (!v) { v = Math.random().toString(36).slice(2, 10); localStorage.setItem('le_visitor', v); }
      return v;
    } catch (e) { return ''; }
  }

  window.leTrack = function (event, data) {
    if (!url) return;
    var row = { action: 'log', event: event, page: location.pathname.split('/').pop() || 'index.html',
                device: /Mobi|Android|iPhone|iPad/.test(navigator.userAgent) ? 'phone/tablet' : 'computer',
                visitor: visitor() };
    for (var k in data || {}) row[k] = data[k];
    var body = JSON.stringify(row);
    try {
      if (navigator.sendBeacon && navigator.sendBeacon(url, new Blob([body], { type: 'text/plain' }))) return;
    } catch (e) { /* fall through */ }
    try { fetch(url, { method: 'POST', body: body, mode: 'no-cors', keepalive: true }).catch(function () {}); } catch (e) { /* ignore */ }
  };

  if (!/admin\.html$/.test(location.pathname)) window.leTrack('visit');
})();
