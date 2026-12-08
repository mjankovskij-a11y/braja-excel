// Colours journal rows when ServiceDesk BraJa (Chrome extension) asks for it.
// Only messages from this SharePoint tenant are accepted; nothing is stored or sent anywhere.
(function () {
  var ALLOWED = 'https://bleiras.sharepoint.com';
  var GREEN = '#A9D08E';
  var st = document.getElementById('st'), lg = document.getElementById('log');
  var ready = false;
  function log(t, cls) {
    var d = document.createElement('div');
    d.textContent = new Date().toTimeString().slice(0, 5) + ' ' + t;
    if (cls) d.className = cls;
    lg.insertBefore(d, lg.firstChild);
    while (lg.children.length > 30) lg.removeChild(lg.lastChild);
  }
  // a green-ish colour (the "reviewed" rows) – not taken as the usual colour of the journal
  function isGreen(c) {
    var m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(String(c || ''));
    if (!m) return false;
    var r = parseInt(m[1], 16), g = parseInt(m[2], 16), b = parseInt(m[3], 16);
    return g > r + 12 && g > b + 12;
  }
  function color(rows, on) {
    rows = (rows || []).map(Number).filter(function (r) { return r > 1 && r < 100000; });
    if (!rows.length) return Promise.resolve({ ok: true, rows: [] });
    return Excel.run(function (ctx) {
      var sh = ctx.workbook.worksheets.getFirst();
      // taking the green back: the usual colour of the neighbouring (not reviewed) rows is put back, not white
      var probes = [];
      if (!on) rows.forEach(function (r) {
        for (var k = 1; k <= 8; k++) [r - k, r + k].forEach(function (x) {
          if (x > 1) { var p = sh.getRange('D' + x).format.fill; p.load('color'); probes.push(p); }
        });
      });
      return ctx.sync().then(function () {
        var base = null;
        for (var i = 0; i < probes.length && !base; i++) {
          var c = String(probes[i].color || '').toUpperCase();
          if (/^#[0-9A-F]{6}$/.test(c) && c !== '#FFFFFF' && !isGreen(c)) base = c;
        }
        rows.forEach(function (r) {
          var f = sh.getRange('C' + r + ':H' + r).format.fill;
          if (on) f.color = GREEN; else if (base) f.color = base; else f.clear();
        });
        return ctx.sync();
      });
    }).then(function () {
      log((on ? 'Nuspalvinta: ' : 'Atšaukta: ') + rows.join(', '));
      return { ok: true, rows: rows };
    }, function (e) {
      log('Klaida: ' + (e && e.message || e), 'err');
      return { error: String(e && e.message || e) };
    });
  }
  window.addEventListener('message', function (e) {
    var d = e.data;
    if (!d || d.braja !== 'color' || e.origin !== ALLOWED || !e.source) return;
    var reply = function (result) { try { e.source.postMessage({ brajaReply: d.id, result: result }, ALLOWED); } catch (x) {} };
    if (!ready) { reply({ error: 'not-ready' }); return; }
    color(d.rows, !!d.on).then(reply);
  });
  Office.onReady(function (info) {
    if (info.host !== Office.HostType.Excel) { st.textContent = 'Šis papildinys skirtas Excel.'; st.className = 'err'; return; }
    ready = true;
    st.textContent = '✓ Paruošta. Kol šis skydelis atidarytas, mygtukas „Pažymėti“ ServiceDesk’e nuspalvina eilutę iš karto.';
    st.className = 'ok';
    // runs in the background: starts with the workbook and keeps working with the pane hidden
    // (shared runtime); the "BraJa" button on the Home tab shows the pane again
    var hide = function () { try { Office.addin.hide(); } catch (x) {} };
    try {
      Office.addin.setStartupBehavior(Office.StartupBehavior.load);
      var b = document.createElement('button');
      b.textContent = 'Paslėpti skydelį (veiks fone)';
      b.style.cssText = 'margin-top:8px;padding:4px 10px;cursor:pointer';
      b.onclick = hide;
      st.parentNode.insertBefore(b, st.nextSibling);
      st.textContent = '✓ Paruošta, veikia fone. Skydelį galite paslėpti – mygtukas „BraJa“ skirtuke Home jį vėl parodys.';
      setTimeout(hide, 2500);
    } catch (x) {
      // without the shared runtime (old manifest): the pane has to stay open
      try {
        Office.context.document.settings.set('Office.AutoShowTaskpaneWithDocument', true);
        Office.context.document.settings.saveAsync();
      } catch (y) {}
    }
  });
})();
