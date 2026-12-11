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
  // a new journal row from the "Registruoti žalą" window in ServiceDesk: at the bottom, or into the block of the same
  // driver / truck. A block is kept as by hand: B (V/T), C (trucks, "ABC123 > FRE145" after a change) and E (driver)
  // merged over the whole block; D (trailer) merged over the rows of the same trailer, a new trailer starts its own cell.
  var key = function (s) { return String(s || '').toUpperCase().replace(/[^A-Z0-9]/g, ''); };
  var words = function (s) { return String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z]+/g, ' ').trim().split(' ').filter(Boolean); };
  // the same person: every word of the shorter name is in the longer one ("Uladzimir Shmarlouski" = "Shmarlouski Uladzimir")
  function sameName(a, b) {
    var x = words(a), y = words(b);
    if (!x.length || !y.length) return false;
    var s = x.length <= y.length ? x : y, l = s === x ? y : x;
    return s.every(function (w) { return l.indexOf(w) >= 0; });
  }
  var names = function (s) { return String(s || '').split(/[\n,;]+/).map(function (x) { return x.trim(); }).filter(Boolean); };
  // rows of the merged cell that holds the given cell (or just that row)
  function span(ctx, sh, addr, row) {
    var ma = sh.getRange(addr).getMergedAreasOrNullObject();
    ma.load('isNullObject');
    return ctx.sync().then(function () {
      if (ma.isNullObject) return { s: row, e: row };
      ma.areas.load('items/rowIndex,items/rowCount');
      return ctx.sync().then(function () { var a = ma.areas.items[0]; return a ? { s: a.rowIndex + 1, e: a.rowIndex + a.rowCount } : { s: row, e: row }; });
    });
  }
  function baseColor(probes) {
    for (var i = 0; i < probes.length; i++) { var c = String(probes[i].color || '').toUpperCase(); if (/^#[0-9A-F]{6}$/.test(c) && c !== '#FFFFFF' && !isGreen(c)) return c; }
    return null;
  }
  function fillRow(sh, t, m) {
    var f = sh.getRange('F' + t); f.numberFormat = [['@']]; f.values = [[m.date || '']];
    sh.getRange('G' + t).values = [[m.source || '']];
    var hh = sh.getRange('H' + t);
    hh.values = [[m.desc || '']];
    if (m.link) hh.hyperlink = { address: m.link, textToDisplay: m.desc || 'Nuotraukos' };
  }
  function append(m) {
    m = m || {};
    var hint = Number(m.blockStart) || 0, wantBlock = hint > 1;
    var truckNow = String(m.truck || '').split(/>|→/).pop().trim(), tk = key(truckNow), who = names(m.driver);
    log('Registruojama: ' + (m.truck || '') + (wantBlock ? ' (į esamą bloką)' : ''));
    return Excel.run(function (ctx) {
      var sh = ctx.workbook.worksheets.getFirst();
      var used = sh.getRange('C1:H20000').getUsedRange(true);
      used.load('rowIndex,rowCount');
      var done = function (t) { return ctx.sync().then(function () { log('Užregistruota: ' + (m.truck || '') + ', eilutė ' + t); return { ok: true, row: t }; }); };
      var bottom = function (t) {
        sh.getRange('B' + t).values = [[m.kind === 'T' ? 'T' : 'V']];
        var cc = sh.getRange('C' + t);
        cc.values = [[m.truck || '']];
        if (m.link) cc.hyperlink = { address: m.link, textToDisplay: m.truck || '' };
        sh.getRange('D' + t).values = [[m.trailer || '']];
        sh.getRange('E' + t).values = [[m.driver || '']];
        var mm = Object.assign({}, m, { link: '' });
        fillRow(sh, t, mm);
        edges(sh, t, t);
        return done(t);
      };
      return ctx.sync().then(function () {
        var last = used.rowIndex + used.rowCount;
        if (!wantBlock) return bottom(last + 1);
        // the block is looked up in the live sheet (ServiceDesk reads a saved copy, rows added a moment ago may be missing)
        var all = sh.getRange('C1:E' + last);
        all.load('values');
        return ctx.sync().then(function () {
          var r = 0;
          all.values.forEach(function (v, i) {
            var row = i + 1;
            if (row < 2) return;
            var byTruck = tk && String(v[0] || '').split(/>|→/).map(key).indexOf(tk) >= 0;
            var byDriver = who.length && names(v[2]).some(function (n) { return who.some(function (w) { return sameName(n, w); }); });
            if ((byTruck || byDriver) && (!r || Math.abs(row - hint) <= Math.abs(r - hint))) r = row;
          });
          if (!r) return bottom(last + 1);
          var bs, be, ds, cTop;
          return span(ctx, sh, 'C' + r, r).then(function (c) {
            return span(ctx, sh, 'E' + r, r).then(function (e) { bs = Math.min(c.s, e.s); be = Math.max(c.e, e.e); cTop = c.s; });
          }).then(function () {
            return span(ctx, sh, 'D' + be, be).then(function (d) { ds = Math.max(d.s, bs); });
          }).then(function () {
            var cCell = sh.getRange('C' + cTop), dCell = sh.getRange('D' + ds), cols = sh.getRange('B' + bs + ':E' + be);
            cCell.load('hyperlink'); dCell.load('values'); cols.load('values');
            var t = be + 1, probes = [];
            sh.getRange(t + ':' + t).insert(Excel.InsertShiftDirection.down);
            sh.getRange('A' + t + ':H' + t).copyFrom('A' + be + ':H' + be, Excel.RangeCopyType.formats);
            for (var k = 1; k <= 8; k++) [bs - k, t + k].forEach(function (x) { if (x > 1) { var p = sh.getRange('D' + x).format.fill; p.load('color'); probes.push(p); } });
            return ctx.sync().then(function () {
              var base = baseColor(probes);
              if (base) sh.getRange('F' + t + ':H' + t).format.fill.color = base;
              // B, C, E merged over the whole block; the text (first filled cell of each column) stays on top
              var first = function (ci) { for (var i = 0; i < cols.values.length; i++) { var x = String(cols.values[i][ci] == null ? '' : cols.values[i][ci]).trim(); if (x) return x; } return ''; };
              var bv = first(0), cv = first(1), ev = first(3);
              ['B', 'C', 'E'].forEach(function (col) { var g = sh.getRange(col + bs + ':' + col + t); g.unmerge(); g.merge(false); });
              if (bv) sh.getRange('B' + bs).values = [[bv]];
              if (ev) sh.getRange('E' + bs).values = [[ev]];
              // trucks: the new one is added after ">" when the driver moved to another truck; the folder link stays
              var nv = tk && key(cv.split(/>|→/).pop()) !== tk ? (cv ? cv + ' > ' + truckNow : truckNow) : cv;
              var top = sh.getRange('C' + bs);
              top.values = [[nv]];
              var hl = cCell.hyperlink;
              if (hl && hl.address) top.hyperlink = { address: hl.address, textToDisplay: nv };
              // trailer: the same one – its cell grows; another one – a cell of its own in the new row
              var dv = String(dCell.values[0][0] || '').trim();
              var dg = sh.getRange('D' + ds + ':D' + t);
              dg.unmerge();
              if (!key(m.trailer) || key(m.trailer) === key(dv)) dg.merge(false);
              else {
                if (t - 1 > ds) sh.getRange('D' + ds + ':D' + (t - 1)).merge(false);
                sh.getRange('D' + t).values = [[String(m.trailer).trim()]];
              }
              fillRow(sh, t, m);
              edges(sh, bs, t);
              if (key(m.trailer) && key(m.trailer) !== key(dv)) { var lb = sh.getRange('D' + t).format.borders.getItem('EdgeTop'); lb.style = 'Continuous'; lb.weight = 'Thin'; lb.color = '#000000'; }
              return done(t);
            });
          });
        });
      });
    }).catch(function (e) {
      log('Klaida registruojant: ' + (e && e.message || e), 'err');
      return { error: String(e && e.message || e) };
    });
  }
  // where a registration under an existing block will go (read only): the block of the same driver / truck nearest
  // to the row ServiceDesk found, and the folder link on its truck cell – the photos are put there before the row is added
  function locate(m) {
    m = m || {};
    var hint = Number(m.blockStart) || 0;
    var tk = key(String(m.truck || '').split(/>|→/).pop()), who = names(m.driver);
    return Excel.run(function (ctx) {
      var sh = ctx.workbook.worksheets.getFirst();
      var used = sh.getRange('C1:H20000').getUsedRange(true);
      used.load('rowIndex,rowCount');
      return ctx.sync().then(function () {
        var all = sh.getRange('C1:E' + (used.rowIndex + used.rowCount));
        all.load('values');
        return ctx.sync().then(function () {
          var r = 0;
          all.values.forEach(function (v, i) {
            var row = i + 1;
            if (row < 2) return;
            var byTruck = tk && String(v[0] || '').split(/>|→/).map(key).indexOf(tk) >= 0;
            var byDriver = who.length && names(v[2]).some(function (n) { return who.some(function (w) { return sameName(n, w); }); });
            if ((byTruck || byDriver) && (!r || Math.abs(row - hint) <= Math.abs(r - hint))) r = row;
          });
          if (!r) return { ok: true, found: false };
          var bs, be, cTop;
          return span(ctx, sh, 'C' + r, r).then(function (c) {
            return span(ctx, sh, 'E' + r, r).then(function (e) { bs = Math.min(c.s, e.s); be = Math.max(c.e, e.e); cTop = c.s; });
          }).then(function () {
            var cc = sh.getRange('C' + cTop);
            cc.load('values,hyperlink');
            return ctx.sync().then(function () {
              var hl = cc.hyperlink;
              return { ok: true, found: true, bs: bs, be: be, truck: String(cc.values[0][0] || ''), link: (hl && hl.address) || '' };
            });
          });
        });
      });
    }).catch(function (e) { return { error: String(e && e.message || e) }; });
  }
  // KEITIMAS.xlsx (the change plan): sheets "VILK<week>" / "TRAL<week>" (autovežiai), the newest first in the workbook.
  // The returning driver's row (column "grizta") of the truck: from B to "masina" green after "OK", red after an estimate;
  // the leaving driver ("isvaziuoja") blue when the truck has a new act but its trailer has none.
  var PLAN_GREEN = '#00B050', PLAN_RED = '#FF0000', PLAN_BLUE = '#00B0F0';
  var colL = function (i) { var s = ''; i++; while (i > 0) { var r = (i - 1) % 26; s = String.fromCharCode(65 + r) + s; i = Math.floor((i - 1) / 26); } return s; };
  var plain = function (x) { return String(x == null ? '' : x).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').trim(); };
  function plan(m) {
    m = m || {};
    var tk = key(m.truck), who = names(m.driver), pre = m.kind === 'tral' ? 'TRAL' : 'VILK';
    if (!tk) return Promise.resolve({ error: 'no-truck' });
    return Excel.run(function (ctx) {
      var wss = ctx.workbook.worksheets;
      wss.load('items/name,items/position');
      return ctx.sync().then(function () {
        var re = new RegExp('^' + pre + '\\s*\\d+$', 'i');
        var list = wss.items.filter(function (w) { return re.test(String(w.name).trim()); }).sort(function (a, b) { return a.position - b.position; }).slice(0, 3);
        if (!list.length) return { error: 'no-sheet' };
        var used = list.map(function (w) { var u = w.getUsedRange(true); u.load('values,rowIndex,columnIndex'); return u; });
        return ctx.sync().then(function () {
          for (var s = 0; s < list.length; s++) {
            var vals = used[s].values, r0 = used[s].rowIndex, c0 = used[s].columnIndex;
            var hr = -1, cG = -1, cM = -1, cI = -1, cJ = -1;
            for (var i = 0; i < Math.min(vals.length, 10) && hr < 0; i++) {
              var row = vals[i].map(plain), at = row.indexOf('masina');
              if (at >= 0) { hr = i; cM = at; cG = row.indexOf('grizta'); cI = row.indexOf('isvaziuoja'); cJ = row.indexOf('perseda'); }
            }
            if (hr < 0) continue;
            var hits = [];
            for (var j = hr + 1; j < vals.length; j++) if (String(vals[j][cM] || '').split(/[\/,;\s]+/).map(key).indexOf(tk) >= 0) hits.push(j);
            // a driver who brings 2, 3 or 4 trucks: a truck not in "masina" is found by the driver's name and written into C
            var extra = false;
            if (!hits.length && who.length && cG >= 0) for (j = hr + 1; j < vals.length && !extra; j++) if (names(vals[j][cG]).some(function (n) { return who.some(function (w) { return sameName(n, w); }); })) { hits.push(j); extra = true; }
            if (!hits.length) continue;
            var pick = -1, k;
            // the row of this driver (he hands the truck over); otherwise the first row of the truck with a returning driver
            if (who.length && cG >= 0) for (k = 0; k < hits.length && pick < 0; k++) if (names(vals[hits[k]][cG]).some(function (n) { return who.some(function (w) { return sameName(n, w); }); })) pick = hits[k];
            if (pick < 0 && cG >= 0) for (k = 0; k < hits.length && pick < 0; k++) if (String(vals[hits[k]][cG] || '').trim()) pick = hits[k];
            if (pick < 0) pick = hits[0];
            var sh = list[s], name = sh.name, R = r0 + pick + 1;
            var tcol = cI;
            // a change of trucks ("MFA495/NDV718" + "NDV718 -> … -> MFA495"): the "perseda" cell instead of the leaving driver's
            if (/\//.test(String(vals[pick][cM] || '')) && cJ >= 0 && /->/.test(String(vals[pick][cJ] || ''))) tcol = cJ;
            if (extra) tcol = -1;
            // what is coloured already (green / red row, green / blue leaving driver) is left as it is
            var bF = sh.getRange('B' + R).format.fill, tF = tcol >= 0 ? sh.getRange(colL(c0 + tcol) + R).format.fill : null;
            bF.load('color'); if (tF) tF.load('color');
            return ctx.sync().then(function () {
              var bc = String(bF.color || '').toUpperCase(), tc = tF ? String(tF.color || '').toUpperCase() : '';
              var setRow = bc !== PLAN_GREEN && bc !== PLAN_RED;
              // an empty cell (no driver written) is not coloured
              // the leaving cell: only an uncoloured one with a driver in it (not "STABDOMAS …", "PRIVEZTI DOKUMENTUS", a trainee) –
              // a cell coloured already (grey, green, blue…) is left as it is, and then nothing goes into PPA either (keptLeave)
              var tTxt = String(vals[pick][tcol] || '').trim();
              var setT = !!tF && tTxt !== '' && !/stabdom|priv[eė]\w*\s+dokument|mokin|perve[zž]/i.test(tTxt) && (m.trailerMissing || m.trailerOk) && uncolored(tc);
              // an extra truck colours the row up to the driver (the "masina" cell belongs to the other truck)
              if (setRow) sh.getRange('B' + R + ':' + colL(c0 + cM - (extra ? 1 : 0)) + R).format.fill.color = m.result === 'samata' ? PLAN_RED : PLAN_GREEN;
              if (extra) {
                var cIdx = 2 - c0, curC = cIdx >= 0 ? String(vals[pick][cIdx] || '').trim() : '';
                var pl = String(m.truck || '').toUpperCase().replace(/\s+/g, '');
                if (curC.split(/[\/,;\s]+/).map(key).indexOf(tk) < 0) sh.getRange('C' + R).values = [[curC ? curC + ', ' + pl : pl]];
              }
              if (setT) tF.color = m.trailerMissing ? PLAN_BLUE : PLAN_GREEN;
              return ctx.sync().then(function () {
                log('Keitimo planas ' + name + ', eilutė ' + R + ': ' + (setRow ? (m.result === 'samata' ? 'raudona' : 'žalia') : 'eilutė jau pažymėta') + (setT ? (m.trailerMissing ? ' + žydra' : ' + žalia') : ''));
                return { ok: true, sheet: name, row: R, extraTruck: extra, keptRow: !setRow, keptLeave: !!tF && (m.trailerMissing || m.trailerOk) && !setT };
              });
            });
          }
          return { error: 'not-found' };
        });
      });
    }).catch(function (e) { return { error: String(e && e.message || e) }; });
  }
  // PPA_vilk.xlsx / PPA_tral.xlsx (acts check): weekly sheets "2026.12.07 (49)", the newest first after "naujas".
  // A plate, B driver, C/D truck act and E/F trailer act on the two check days of row 2: "+" (good) / "-" (bad);
  // no trailer by Infotrans – its cell grey and empty.
  var GOOD = { fill: '#C6EFCE', font: '#006100' }, BAD = { fill: '#FFC7CE', font: '#9C0006' }, NONE = '#A6A6A6';
  function acts(m) {
    m = m || {};
    var pk = key(m.plate);
    if (!pk) return Promise.resolve({ error: 'no-truck' });
    return Excel.run(function (ctx) {
      var wss = ctx.workbook.worksheets;
      wss.load('items/name,items/position');
      return ctx.sync().then(function () {
        var sh = wss.items.filter(function (w) { return /^\s*\d{4}\.\d{2}\.\d{2}/.test(w.name); }).sort(function (a, b) { return a.position - b.position; })[0];
        if (!sh) return { error: 'no-sheet' };
        var rg = sh.getRange('A1:F400');
        rg.load('text');
        return ctx.sync().then(function () {
          var tx = rg.text;
          // the check day: the last one of row 2 that has come (12.07 / 12.11 …)
          var now = new Date(), today = (now.getMonth() + 1) * 100 + now.getDate();
          var md = function (s) { var x = /(\d{1,2})\.(\d{1,2})\s*$/.exec(String(s || '')); if (!x) return 0; var v = Number(x[1]) * 100 + Number(x[2]); return v - today > 600 ? v - 1200 : today - v > 600 ? v + 1200 : v; };
          var pickCol = function (a, b) { var da = md(tx[1][a]), db = md(tx[1][b]); return db && db <= today ? b : a; };
          // the first check always goes into the first day's columns (C, E); the second ones are for "išsitaisė"
          var cT = 2, cP = 4;
          var row = -1, free = -1;
          for (var i = 2; i < tx.length; i++) {
            var a = String(tx[i][0] || '').trim();
            if (a && key(a) === pk) { row = i; break; }
            if (!a && free < 0 && !String(tx[i][1] || '').trim()) free = i;
          }
          var isNew = row < 0;
          if (isNew) row = free;
          if (row < 0) return { error: 'no-room' };
          var R = row + 1, L = 'ABCDEF';
          if (isNew) sh.getRange('A' + R).values = [[String(m.plate).toUpperCase()]];
          if (m.driver && (isNew || !String(tx[row][1] || '').trim())) sh.getRange('B' + R).values = [[m.driver]];
          // only the sign – the table colours "+" / "-" by itself (conditional formatting)
          var put = function (col, ok) { sh.getRange(L[col] + R).values = [[ok ? '+' : '-']]; };
          put(cT, !!m.truckOk);
          if (m.noTrailer) { var p = sh.getRange(L[cP] + R); p.values = [['']]; p.format.fill.color = NONE; }
          else put(cP, !!m.trailerOk);
          var name = sh.name;
          return ctx.sync().then(function () {
            log('Aktų lentelė ' + name + ', eilutė ' + R + ': vilkikas ' + (m.truckOk ? '+' : '-') + ', priekaba ' + (m.noTrailer ? 'nėra' : m.trailerOk ? '+' : '-'));
            return { ok: true, sheet: name, row: R, added: isNew };
          });
        });
      });
    }).catch(function (e) { return { error: String(e && e.message || e) }; });
  }
  // "Sutikrinti aktus" in ServiceDesk: every row of the newest VILK and TRAL sheets whose reception cell is not coloured yet.
  // The reception: "isvaziuoja" driver takes the truck in "masina" (after "A/B" – the last one, the first came back);
  // a change of trucks written in "perseda" ("NDV718 -> Ruziev Sokhibjon -> MFA495") – that driver, the last truck, that cell.
  // notes in brackets ("( Is Marijampoles )", "(67442136)", "( ABC )") are left out of names and plates
  var clean = function (s) { return String(s || '').replace(/\([^)]*\)?/g, ' ').replace(/\s+/g, ' ').trim(); };
  var firstPlate = function (s) { return clean(s).split(/[\/,;\s]+/).filter(function (p) { return key(p).length >= 5; })[0] || ''; };
  var uncolored = function (c) { c = String(c || '').toUpperCase(); return !c || c === '#FFFFFF'; };
  // BETA (Servicedesk+ "Grįžusių mašinų patikrinimas"): rows of the newest VILK / TRAL week whose returning driver (grizta)
  // or truck (masina) is not coloured yet – only read, nothing is changed
  function retList() {
    return Excel.run(function (ctx) {
      var wss = ctx.workbook.worksheets;
      wss.load('items/name,items/position');
      return ctx.sync().then(function () {
        var sheets = ['VILK', 'TRAL'].map(function (pre) {
          var re = new RegExp('^' + pre + '\\s*\\d+$', 'i');
          return wss.items.filter(function (w) { return re.test(String(w.name).trim()); }).sort(function (a, b) { return a.position - b.position; })[0];
        }).filter(Boolean);
        var used = sheets.map(function (w) { var u = w.getUsedRange(true); u.load('values,rowIndex,columnIndex'); return u; });
        return ctx.sync().then(function () {
          var jobs = [];
          sheets.forEach(function (sh, s) {
            var vals = used[s].values, r0 = used[s].rowIndex, c0 = used[s].columnIndex, hr = -1, cG = -1, cM = -1;
            for (var i = 0; i < Math.min(vals.length, 10) && hr < 0; i++) { var row = vals[i].map(plain), at = row.indexOf('masina'); if (at >= 0) { hr = i; cM = at; cG = row.indexOf('grizta'); } }
            if (hr < 0 || cG < 0) return;
            for (var j = hr + 1; j < vals.length; j++) {
              var E = clean(vals[j][cG]);
              var plates = clean(vals[j][cM]).split(/[\/,;\s]+/).filter(function (p) { return key(p).length >= 5; });
              if (!plates.length || !E || !/[a-ząčęėįšųūž]/i.test(E) || /stabdom|priv[eė]\w*\s+dokument|mokin|perve[zž]/i.test(E)) continue;
              var R = r0 + j + 1, fe = sh.getRange(colL(c0 + cG) + R).format.fill, fm = sh.getRange(colL(c0 + cM) + R).format.fill;
              fe.load('color'); fm.load('color');
              jobs.push({ sheet: sh.name, row: R, kind: /^TRAL/i.test(sh.name) ? 'tral' : 'vilk', driver: E, truck: plates[0], plates: plates, fe: fe, fm: fm });
            }
          });
          return ctx.sync().then(function () {
            return { ok: true, jobs: jobs.filter(function (x) { return uncolored(x.fe.color) || uncolored(x.fm.color); }).map(function (x) {
              return { sheet: x.sheet, row: x.row, kind: x.kind, driver: x.driver, truck: x.truck, plates: x.plates };
            }) };
          });
        });
      });
    }).catch(function (e) { return { error: String(e && e.message || e) }; });
  }
  function planList() {
    return Excel.run(function (ctx) {
      var wss = ctx.workbook.worksheets;
      wss.load('items/name,items/position');
      return ctx.sync().then(function () {
        var sheets = ['VILK', 'TRAL'].map(function (pre) {
          var re = new RegExp('^' + pre + '\\s*\\d+$', 'i');
          return wss.items.filter(function (w) { return re.test(String(w.name).trim()); }).sort(function (a, b) { return a.position - b.position; })[0];
        }).filter(Boolean);
        var used = sheets.map(function (w) { var u = w.getUsedRange(true); u.load('values,rowIndex,columnIndex,rowCount'); return u; });
        return ctx.sync().then(function () {
          var jobs = [], probes = [], fonts = [];
          sheets.forEach(function (sh, s) {
            var vals = used[s].values, r0 = used[s].rowIndex, c0 = used[s].columnIndex;
            var hr = -1, cM = -1, cI = -1, cJ = -1, week = '';
            for (var i = 0; i < Math.min(vals.length, 10) && hr < 0; i++) {
              var row = vals[i].map(plain), at = row.indexOf('masina');
              vals[i].forEach(function (x) { var d = /(\d{4})\.(\d{2})\.(\d{2})/.exec(String(x || '')); if (d && !week) week = d[1] + '-' + d[2] + '-' + d[3]; });
              if (at >= 0) { hr = i; cM = at; cI = row.indexOf('isvaziuoja'); cJ = row.indexOf('perseda'); }
            }
            if (hr < 0 || cI < 0) return;
            for (var j = hr + 1; j < vals.length; j++) {
              var F = String(vals[j][cM] || '').trim(), G = String(vals[j][cI] || '').trim(), J = cJ >= 0 ? String(vals[j][cJ] || '').trim() : '';
              var plates = clean(F).split(/[\/,;\s]+/).filter(function (p) { return key(p).length >= 5; });
              if (!plates.length) continue;
              var here = [];
              var nameOk = G && /[a-ząčęėįšųūž]/.test(G) && !/stabdom|priv[eė]\w*\s+dokument|mokin|perve[zž]/i.test(G); // "STABDOMAS BRE", "PRIVEZTI DOKUMENTUS", "Mokinio pervezimas" – not a driver
              if (plates.length > 1 && /->/.test(J)) {
                // "MFA495/NDV718" + "NDV718 -> Ruziev Sokhibjon -> MFA495": Ruziev takes MFA495 (the "perseda" cell),
                // the leaving driver in G takes the truck the change starts from (NDV718)
                var parts = J.split(/\s*->\s*/).map(function (x) { return x.trim(); }).filter(Boolean);
                var truck = firstPlate(parts[parts.length - 1]), drv = clean(parts.slice(1, -1).join(' '));
                if (key(truck).length >= 5 && drv) here.push({ col: colL(c0 + cJ), truck: truck, driver: drv });
                var from = firstPlate(parts[0]);
                if (key(from).length < 5 || key(from) === key(truck)) from = plates.filter(function (p) { return key(p) !== key(truck); })[0] || '';
                if (nameOk && from) here.push({ col: colL(c0 + cI), truck: from, driver: clean(G) });
              } else if (G && /mokinys/i.test(J)) {
                // a trainee ("Mokinys" in "perseda"): not checked – his cell goes grey and struck through
                here.push({ col: colL(c0 + cI), truck: plates[plates.length - 1], driver: clean(G), mokinys: true });
              } else if (nameOk) {
                here.push({ col: colL(c0 + cI), truck: plates[plates.length - 1], driver: clean(G) });
              }
              here.forEach(function (job) {
                var R = r0 + j + 1, cell = sh.getRange(job.col + R), fl = cell.format.fill, fo = cell.format.font;
                fl.load('color'); fo.load('strikethrough');
                probes.push(fl); fonts.push(fo);
                job.sheet = sh.name; job.row = R; job.kind = /^TRAL/i.test(sh.name) ? 'tral' : 'vilk'; job.week = week;
                jobs.push(job);
              });
            }
          });
          return ctx.sync().then(function () {
            // left out what is decided already: a cell with any colour (green, blue, grey…), and a trainee already struck through
            return { ok: true, rows: jobs.filter(function (x, i) { var k = String(probes[i].color || '').toUpperCase(); return x.mokinys ? fonts[i].strikethrough !== true : uncolored(k); }) };
          });
        });
      });
    }).catch(function (e) { return { error: String(e && e.message || e) }; });
  }
  // colours given cells: [{ sheet, addr, color }]
  function planSet(cells) {
    cells = (cells || []).filter(function (c) { return c && c.sheet && /^[A-Z]{1,3}\d{1,5}$/.test(c.addr) && /^#[0-9A-F]{6}$/i.test(c.color); });
    if (!cells.length) return Promise.resolve({ ok: true, n: 0 });
    return Excel.run(function (ctx) {
      cells.forEach(function (c) { var g = ctx.workbook.worksheets.getItem(c.sheet).getRange(c.addr); g.format.fill.color = c.color; if (c.strike) g.format.font.strikethrough = true; });
      return ctx.sync().then(function () { log('Keitimo planas: nuspalvinta ' + cells.length + ' langel.'); return { ok: true, n: cells.length }; });
    }).catch(function (e) { return { error: String(e && e.message || e) }; });
  }
  // "Patikrinti ar išsitaisė" (end of the week): the rows of the newest week sheet of PPA_vilk / PPA_tral
  function actsList() {
    return Excel.run(function (ctx) {
      var wss = ctx.workbook.worksheets;
      wss.load('items/name,items/position');
      return ctx.sync().then(function () {
        var sh = wss.items.filter(function (w) { return /^\s*\d{4}\.\d{2}\.\d{2}/.test(w.name); }).sort(function (a, b) { return a.position - b.position; })[0];
        if (!sh) return { error: 'no-sheet' };
        var rg = sh.getRange('A1:F400');
        rg.load('text');
        var name = sh.name;
        return ctx.sync().then(function () {
          var tx = rg.text, d = /(\d{4})\.(\d{2})\.(\d{2})/.exec(name), rows = [];
          for (var i = 2; i < tx.length; i++) {
            var a = String(tx[i][0] || '').trim();
            if (!a) continue;
            rows.push({ row: i + 1, plate: a, driver: clean(tx[i][1]), c: String(tx[i][2] || '').trim(), d: String(tx[i][3] || '').trim(), e: String(tx[i][4] || '').trim(), f: String(tx[i][5] || '').trim() });
          }
          return { ok: true, sheet: name, week: d ? d[1] + '-' + d[2] + '-' + d[3] : '', days: [String(tx[1][2] || ''), String(tx[1][3] || '')], rows: rows };
        });
      });
    }).catch(function (e) { return { error: String(e && e.message || e) }; });
  }
  // writes "+" / "-" into given cells of a sheet: { sheet, cells: [{ addr, value }] }
  function actsSet(m) {
    m = m || {};
    var cells = (m.cells || []).filter(function (c) { return c && /^[C-F]\d{1,4}$/.test(c.addr) && (c.value === '+' || c.value === '-'); });
    if (!m.sheet || !cells.length) return Promise.resolve({ ok: true, n: 0 });
    return Excel.run(function (ctx) {
      var sh = ctx.workbook.worksheets.getItem(m.sheet);
      cells.forEach(function (c) { sh.getRange(c.addr).values = [[c.value]]; });
      return ctx.sync().then(function () { log('Aktų lentelė ' + m.sheet + ': ' + cells.map(function (c) { return c.addr + ' ' + c.value; }).join(', ')); return { ok: true, n: cells.length }; });
    }).catch(function (e) { return { error: String(e && e.message || e) }; });
  }
  // thin black lines round the merged truck cells (B–E) and the rows of the block (F–H), as in hand-made blocks
  function edges(sh, bs, be) {
    var lines = function (rg, list) { list.forEach(function (k) { var b = rg.format.borders.getItem(k); b.style = 'Continuous'; b.weight = 'Thin'; b.color = '#000000'; }); };
    lines(sh.getRange('B' + bs + ':E' + be), ['EdgeTop', 'EdgeBottom', 'EdgeLeft', 'EdgeRight', 'InsideVertical']);
    lines(sh.getRange('F' + bs + ':H' + be), ['EdgeTop', 'EdgeBottom', 'EdgeLeft', 'EdgeRight', 'InsideVertical']);
    if (be > bs) lines(sh.getRange('F' + bs + ':H' + be), ['InsideHorizontal']);
    // the merged cells (V/T, trucks, trailers, driver) in the middle of their height, as the hand-made ones
    sh.getRange('B' + bs + ':E' + be).format.verticalAlignment = 'Center';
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
    if (!d || (d.braja !== 'color' && d.braja !== 'append' && d.braja !== 'ping' && d.braja !== 'tidy' && d.braja !== 'block' && d.braja !== 'plan' && d.braja !== 'acts' && d.braja !== 'plan-list' && d.braja !== 'ret-list' && d.braja !== 'plan-set' && d.braja !== 'acts-list' && d.braja !== 'acts-set') || e.origin !== ALLOWED || !e.source) return;
    var reply = function (result) { try { e.source.postMessage({ brajaReply: d.id, result: result }, ALLOWED); } catch (x) {} };
    // "ping": the extension checks that this (current) version is running before it asks for a new row
    if (d.braja === 'ping') { reply({ ok: ready, v: 8, types: ['color', 'append', 'tidy', 'block', 'plan', 'acts', 'plan-list', 'plan-set', 'acts-list', 'acts-set', 'ret-list'] }); return; }
    if (!ready) { reply({ error: 'not-ready' }); return; }
    if (d.braja === 'append') { append(d.data).then(reply); return; }
    if (d.braja === 'tidy') { tidy(d.row).then(reply); return; }
    if (d.braja === 'block') { locate(d.data).then(reply); return; }
    if (d.braja === 'plan') { plan(d.data).then(reply); return; }
    if (d.braja === 'acts') { acts(d.data).then(reply); return; }
    if (d.braja === 'plan-list') { planList().then(reply); return; }
    if (d.braja === 'ret-list') { retList().then(reply); return; }
    if (d.braja === 'plan-set') { planSet(d.data && d.data.cells).then(reply); return; }
    if (d.braja === 'acts-list') { actsList().then(reply); return; }
    if (d.braja === 'acts-set') { actsSet(d.data).then(reply); return; }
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
