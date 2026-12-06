/* Excel-Add-in "Liegenschaften – Betriebskosten".
 * Übernimmt die in der App berechnete Abrechnung (Zwischenablage, JSON mit Blättern, Werten, Formeln und Formaten)
 * in die geöffnete Arbeitsmappe. Kein Netzwerkzugriff außer office.js von Microsoft. */
(function () {
  'use strict';
  var MARKER = 'LIEGENSCHAFTEN-BK-1:';
  var data = null;
  var $ = function (id) { return document.getElementById(id); };

  function status(text, kind) {
    var el = $('status');
    el.textContent = text || '';
    el.className = 'status' + (kind ? ' ' + kind : '');
  }

  function parse(text) {
    var t = (text || '').trim();
    if (!t) return null;
    if (t.indexOf(MARKER) !== 0) throw new Error('Das ist keine Abrechnung aus der Liegenschafts-App. Bitte dort „Für Excel-Add-in kopieren“ wählen.');
    var d = JSON.parse(t.slice(MARKER.length));
    if (!d || !Array.isArray(d.sheets)) throw new Error('Unvollständige Daten. Bitte in der App noch einmal kopieren.');
    return d;
  }

  function showInfo() {
    var info = $('info');
    if (!data) { info.hidden = true; $('modes').hidden = true; $('apply').disabled = true; return; }
    info.innerHTML = '';
    var b = document.createElement('b');
    b.textContent = data.title;
    info.appendChild(b);
    var ul = document.createElement('ul');
    data.sheets.forEach(function (s) { var li = document.createElement('li'); li.textContent = s.name; ul.appendChild(li); });
    info.appendChild(ul);
    info.hidden = false;
    $('modes').hidden = false;
    $('apply').disabled = false;
  }

  /** Spaltenbreite in Zeichen → Punkte (Calibri 11) */
  function widthPt(chars) { return Math.round(chars * 5.6 + 5); }
  function colLetter(n) { var s = ''; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }

  function writeSheet(ws, sheet) {
    sheet.cells.forEach(function (c) {
      var ref = c[0], v = c[1], f = c[2], s = c[3] || {};
      var r = ws.getRange(ref);
      if (f) r.formulas = [['=' + f]];
      else if (v !== null && v !== undefined && v !== '') r.values = [[v]];
      if (s.fmt) r.numberFormat = [[s.fmt]];
      var font = r.format.font;
      if (s.bold) font.bold = true;
      if (s.italic) font.italic = true;
      if (s.size) font.size = s.size;
      if (s.color) font.color = '#' + s.color;
      if (s.fill) r.format.fill.color = '#' + s.fill;
      if (s.wrap) { r.format.wrapText = true; r.format.verticalAlignment = 'Top'; }
      if (s.align) r.format.horizontalAlignment = s.align === 'left' ? 'Left' : s.align === 'right' ? 'Right' : 'Center';
    });
    Object.keys(sheet.widths || {}).forEach(function (k) {
      var col = colLetter(Number(k));
      ws.getRange(col + ':' + col).format.columnWidth = widthPt(sheet.widths[k]);
    });
    (sheet.merges || []).forEach(function (m) { ws.getRange(m).merge(false); });
  }

  function apply() {
    var mode = document.querySelector('input[name=mode]:checked').value;
    var sheets = mode === 'eingaben' ? data.sheets.filter(function (s) { return s.name === 'Eingaben'; }) : data.sheets;
    $('apply').disabled = true;
    status('Wird übernommen …');
    Excel.run(function (ctx) {
      var wsc = ctx.workbook.worksheets;
      var items = sheets.map(function (s) { return { s: s, ws: wsc.getItemOrNullObject(s.name) }; });
      return ctx.sync()
        .then(function () {
          // vorhandene Blätter erst umbenennen und nach dem Anlegen löschen (Excel braucht immer mindestens ein Blatt)
          items.forEach(function (it, i) {
            if (it.ws.isNullObject) return;
            if (mode === 'eingaben') it.ws.getRange().clear('Contents');
            else it.ws.name = ('alt ' + i + ' ' + Date.now()).slice(0, 31);
          });
          return ctx.sync();
        })
        .then(function () {
          // erst alle Blätter anlegen, dann füllen: Formeln verweisen auch auf später folgende Blätter
          var targets = items.map(function (it) { return mode === 'eingaben' && !it.ws.isNullObject ? it.ws : wsc.add(it.s.name); });
          items.forEach(function (it, i) { writeSheet(targets[i], it.s); });
          return ctx.sync();
        })
        .then(function () {
          if (mode !== 'eingaben') items.forEach(function (it) { if (!it.ws.isNullObject) it.ws.delete(); });
          return ctx.sync();
        })
        .then(function () {
          var first = data.sheets.filter(function (s) { return s.name.indexOf('Abrechnung') === 0; })[0] || sheets[0];
          wsc.getItem(mode === 'eingaben' ? 'Eingaben' : first.name).activate();
          return ctx.sync();
        });
    })
      .then(function () {
        status(mode === 'eingaben' ? 'Blatt „Eingaben“ aktualisiert. Excel rechnet die anderen Blätter neu.' : sheets.length + ' Blätter angelegt. Bitte die Arbeitsmappe speichern.', 'ok');
      })
      .catch(function (e) {
        status('Fehler: ' + ((e && e.message) || e), 'err');
      })
      .then(function () { $('apply').disabled = !data; });
  }

  function init() {
    $('paste').addEventListener('input', function () {
      try { data = parse(this.value); status(''); } catch (e) { data = null; status(e.message, 'err'); }
      showInfo();
    });
    $('apply').addEventListener('click', apply);
  }

  if (window.Office && Office.onReady) {
    Office.onReady(function (info) {
      if (!info || info.host !== Office.HostType.Excel) { $('nooffice').hidden = false; }
      init();
    });
  } else {
    document.addEventListener('DOMContentLoaded', function () { $('nooffice').hidden = false; init(); });
  }
  // für Tests
  window.__lvAddin = { parse: parse, colLetter: colLetter };
})();
