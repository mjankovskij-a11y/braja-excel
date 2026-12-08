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
  // a new journal row from the "Registruoti žalą" window in ServiceDesk: at the bottom, or right under the same
  // truck's block (cells B–E merged with it, as done by hand)
  function append(m) {
    m = m || {};
    var bs = Number(m.blockStart) || 0, be = Number(m.blockEnd) || 0;
    var block = bs > 1 && be >= bs;
    log('Registruojama: ' + (m.truck || '') + (block ? ' (po eilute ' + be + ')' : ''));
    return Excel.run(function (ctx) {
      var sh = ctx.workbook.worksheets.getFirst();
      var used = sh.getRange('C1:H20000').getUsedRange(true);
      used.load('rowIndex,rowCount');
      var lo = Math.max(2, bs - 80), col = null;
      if (block) { col = sh.getRange('C' + lo + ':C' + (bs + 80)); col.load('values'); }
      return ctx.sync().then(function () {
        if (!block) return;
        // ServiceDesk reads a saved copy of the journal, so rows added a moment ago may be missing there:
        // the block is found again in the live sheet (the row with this truck nearest to the given one, plus its merged cells)
        var key = function (s) { return String(s || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); };
        var want = key(m.truck), r = 0;
        col.values.forEach(function (v, i) { var x = lo + i; if (want && String(v[0] || '').split('>').map(key).indexOf(want) >= 0 && (!r || Math.abs(x - bs) < Math.abs(r - bs))) r = x; });
        if (!r) return;
        var ma = sh.getRange('C' + r).getMergedAreasOrNullObject();
        ma.load('isNullObject');
        return ctx.sync().then(function () {
          if (ma.isNullObject) { bs = r; be = r; return; }
          ma.areas.load('items/rowIndex,items/rowCount');
          return ctx.sync().then(function () {
            var a = ma.areas.items[0];
            if (a) { bs = a.rowIndex + 1; be = a.rowIndex + a.rowCount; } else { bs = r; be = r; }
          });
        });
      }).then(function () {
        var t = block ? be + 1 : used.rowIndex + used.rowCount + 1;
        var probes = [];
        if (block) {
          sh.getRange(t + ':' + t).insert(Excel.InsertShiftDirection.down);
          sh.getRange('A' + t + ':H' + t).copyFrom('A' + be + ':H' + be, Excel.RangeCopyType.formats);
          for (var k = 1; k <= 8; k++) [bs - k, t + k].forEach(function (x) { if (x > 1) { var p = sh.getRange('D' + x).format.fill; p.load('color'); probes.push(p); } });
        }
        return ctx.sync().then(function () {
          if (block) {
            var base = null;
            for (var i = 0; i < probes.length && !base; i++) { var c = String(probes[i].color || '').toUpperCase(); if (/^#[0-9A-F]{6}$/.test(c) && c !== '#FFFFFF' && !isGreen(c)) base = c; }
            if (base) sh.getRange('F' + t + ':H' + t).format.fill.color = base;
            ['B', 'C', 'D', 'E'].forEach(function (col) { var r = sh.getRange(col + bs + ':' + col + t); r.unmerge(); r.merge(false); });
            edges(sh, bs, t);
          } else {
            sh.getRange('B' + t).values = [[m.kind === 'T' ? 'T' : 'V']];
            var cc = sh.getRange('C' + t);
            cc.values = [[m.truck || '']];
            if (m.link) cc.hyperlink = { address: m.link, textToDisplay: m.truck || '' };
            sh.getRange('D' + t).values = [[m.trailer || '']];
            sh.getRange('E' + t).values = [[m.driver || '']];
            edges(sh, t, t);
          }
          var f = sh.getRange('F' + t); f.numberFormat = [['@']]; f.values = [[m.date || '']];
          sh.getRange('G' + t).values = [[m.source || '']];
          var hh = sh.getRange('H' + t);
          hh.values = [[m.desc || '']];
          // under an existing block the truck cell keeps its old folder link – the new folder goes on the description
          if (block && m.link) hh.hyperlink = { address: m.link, textToDisplay: m.desc || 'Nuotraukos' };
          return ctx.sync().then(function () {
            log('Užregistruota: ' + (m.truck || '') + ', eilutė ' + t);
            return { ok: true, row: t };
          });
        });
      });
    }).catch(function (e) {
      log('Klaida registruojant: ' + (e && e.message || e), 'err');
      return { error: String(e && e.message || e) };
    });
  }
  // thin black lines round the merged truck cells (B–E) and the rows of the block (F–H), as in hand-made blocks
  function edges(sh, bs, be) {
    var lines = function (rg, list) { list.forEach(function (k) { var b = rg.format.borders.getItem(k); b.style = 'Continuous'; b.weight = 'Thin'; b.color = '#000000'; }); };
    lines(sh.getRange('B' + bs + ':E' + be), ['EdgeTop', 'EdgeBottom', 'EdgeLeft', 'EdgeRight', 'InsideVertical']);
    lines(sh.getRange('F' + bs + ':H' + be), ['EdgeTop', 'EdgeBottom', 'EdgeLeft', 'EdgeRight', 'InsideVertical']);
    if (be > bs) lines(sh.getRange('F' + bs + ':H' + be), ['InsideHorizontal']);
  }
  // redraws the lines of the block that holds the given row (its merged truck cell)
  function tidy(row) {
    row = Number(row) || 0;
    if (row < 2) return Promise.resolve({ error: 'row' });
    return Excel.run(function (ctx) {
      var sh = ctx.workbook.worksheets.getFirst();
      var ma = sh.getRange('C' + row).getMergedAreasOrNullObject();
      ma.load('isNullObject');
      return ctx.sync().then(function () {
        if (ma.isNullObject) return { bs: row, be: row };
        ma.areas.load('items/rowIndex,items/rowCount');
        return ctx.sync().then(function () { var a = ma.areas.items[0]; return a ? { bs: a.rowIndex + 1, be: a.rowIndex + a.rowCount } : { bs: row, be: row }; });
      }).then(function (b) { edges(sh, b.bs, b.be); return ctx.sync().then(function () { log('Linijos sutvarkytos: ' + b.bs + '–' + b.be); return { ok: true, bs: b.bs, be: b.be }; }); });
    }).catch(function (e) { return { error: String(e && e.message || e) }; });
  }
  window.addEventListener('message', function (e) {
    var d = e.data;
    if (!d || (d.braja !== 'color' && d.braja !== 'append' && d.braja !== 'ping' && d.braja !== 'tidy') || e.origin !== ALLOWED || !e.source) return;
    var reply = function (result) { try { e.source.postMessage({ brajaReply: d.id, result: result }, ALLOWED); } catch (x) {} };
    // "ping": the extension checks that this (current) version is running before it asks for a new row
    if (d.braja === 'ping') { reply({ ok: ready, v: 3, types: ['color', 'append'] }); return; }
    if (!ready) { reply({ error: 'not-ready' }); return; }
    if (d.braja === 'append') { append(d.data).then(reply); return; }
    if (d.braja === 'tidy') { tidy(d.row).then(reply); return; }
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
