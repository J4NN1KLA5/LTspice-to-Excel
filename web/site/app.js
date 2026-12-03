// LTspice to Excel (Web) – Bedienung und Vorschau, Abläufe wie in der Windows-Fassung
// Copyright (c) 2026 J4NN1KLA5 – Lizenz: AGPL-3.0
(function () {
  'use strict';
  var L = window.LTX;
  function $(id) { return document.getElementById(id); }
  var XCol = $('XCol'), XUnit = $('XUnit'), YUnit = $('YUnit'), PointSize = $('PointSize'), Density = $('Density'), YCols = $('YCols');
  var TitleBox = $('TitleBox'), XLabel = $('XLabel'), XMin = $('XMin'), XMax = $('XMax'), XStep = $('XStep');
  var YLabel = $('YLabel'), YMin = $('YMin'), YMax = $('YMax'), YStep = $('YStep'), PmaxBox = $('PmaxBox');
  var XLog = $('XLog'), YLog = $('YLog'), MinorGrid = $('MinorGrid'), LegendBox = $('LegendBox'), TangentBox = $('TangentBox');
  var DropZone = $('DropZone'), FileInput = $('FileInput'), DropTitle = $('DropTitle'), DropSub = $('DropSub');
  var Status = $('Status'), ExtraInfo = $('ExtraInfo'), StepInfo = $('StepInfo'), BtnCreate = $('BtnCreate');
  var Plot = $('Plot'), PreviewEmpty = $('PreviewEmpty');

  var ds = null, plan = null, suppress = false;

  for (var i = 2; i <= 8; i++) PointSize.add(new Option(String(i)));
  PointSize.selectedIndex = 1;
  ['Alle Messpunkte', 'Fein ausgedünnt', 'Mittel ausgedünnt', 'Grob ausgedünnt'].forEach(function (s) { Density.add(new Option(s)); });

  // ---------- Als App installieren ----------
  var standalone = window.matchMedia('(display-mode: standalone)').matches || navigator.standalone === true;
  var ios = /iPad|iPhone|iPod/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
  // Offline-Speicher nur in der installierten App, die normale Webseite speichert nichts im Browser
  if (standalone && 'serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(function () {});
  var BtnInstall = $('BtnInstall'), InstallHint = $('InstallHint'), installEvent = null;
  window.addEventListener('beforeinstallprompt', function (e) { e.preventDefault(); installEvent = e; BtnInstall.hidden = false; });
  window.addEventListener('appinstalled', function () { BtnInstall.hidden = true; });
  BtnInstall.addEventListener('click', function () {
    if (!installEvent) return;
    installEvent.prompt(); installEvent = null; BtnInstall.hidden = true;
  });
  if (!standalone && ios) {   // Safari auf iPad/iPhone kennt keinen Installieren-Knopf
    InstallHint.textContent = 'Als App: Teilen-Symbol → „Zum Home-Bildschirm“';
    InstallHint.hidden = false;
  }

  // ---------- Hell / Dunkel (Vorschau bleibt immer hell, wie in Excel) ----------
  var BtnTheme = $('BtnTheme');
  function isDark() { return document.documentElement.getAttribute('data-theme') === 'dark'; }
  BtnTheme.setAttribute('aria-checked', String(isDark()));
  BtnTheme.addEventListener('click', function () {
    var dark = !isDark();
    applyTheme(dark);
    BtnTheme.setAttribute('aria-checked', String(dark));
    try { localStorage.setItem('theme', dark ? 'dark' : 'light'); } catch (e) {}
  });

  // ---------- Datei laden (Ziehen oder Klicken) ----------
  var dragDepth = 0;
  window.addEventListener('dragenter', function (e) { e.preventDefault(); dragDepth++; document.body.classList.add('dragging'); });
  window.addEventListener('dragleave', function () { if (--dragDepth <= 0) { dragDepth = 0; document.body.classList.remove('dragging'); } });
  window.addEventListener('dragover', function (e) { e.preventDefault(); e.dataTransfer.dropEffect = 'copy'; });
  window.addEventListener('drop', function (e) {
    e.preventDefault(); dragDepth = 0; document.body.classList.remove('dragging');
    var f = e.dataTransfer.files;
    if (f && f.length > 0) loadFile(f[0]);
  });
  DropZone.addEventListener('keydown', function (e) { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); FileInput.click(); } });
  FileInput.addEventListener('change', function () { if (FileInput.files.length > 0) loadFile(FileInput.files[0]); FileInput.value = ''; });

  function setStatus(text, kind) {
    Status.textContent = text;
    Status.className = kind < 0 ? 'bad' : kind > 0 ? 'ok' : '';
  }

  function loadFile(file) {
    file.arrayBuffer().then(function (buf) {
      var d;
      try { d = L.parse(new Uint8Array(buf), file.name); }
      catch (ex) { setStatus('Die Datei konnte nicht gelesen werden: ' + ex.message, -1); return; }
      ds = d;
      suppress = true;
      try {
      DropTitle.textContent = file.name;
      DropSub.textContent = ds.analysis + '  ·  ' + ds.pointCount.toLocaleString('de-DE') + ' Werte' +
        (ds.blocks.length > 1 ? '  ·  ' + ds.blocks.length + ' Kurven (.step)' : '');
      XCol.innerHTML = ''; YCols.innerHTML = '';
      var dy = defaultY(ds);
      ds.names.forEach(function (n, j) {
        var txt = n + (ds.units[j].length > 0 ? '   [' + ds.units[j] + ']' : '');
        XCol.add(new Option(txt));
        var lb = document.createElement('label'); lb.className = 'check';
        var cb = document.createElement('input'); cb.type = 'checkbox'; cb.dataset.col = j; cb.checked = j === dy;
        var sp = document.createElement('span'); sp.textContent = txt;
        cb.addEventListener('change', function () { if (!suppress) { autoAxis(false, false, true); smartZoom(false); refresh(); } });
        lb.appendChild(cb); lb.appendChild(sp); YCols.appendChild(lb);
      });
      XCol.disabled = false;
      XCol.selectedIndex = 0;
      // dichte LTspice-Sweeps verschmelzen sonst zu einer Linie
      Density.selectedIndex = ds.blocks.reduce(function (m, b) { return Math.max(m, b.rows.length); }, 0) > 300 ? 2 : 0;
      TitleBox.value = file.name.replace(/\.[^.]*$/, '');
      StepInfo.textContent = 'Die Datei enthält ' + ds.blocks.length + ' Simulationsläufe (.step). Jeder Lauf wird eine eigene Kurve.';
      StepInfo.hidden = ds.blocks.length <= 1;
      } finally { suppress = false; }
      PreviewEmpty.hidden = true; Plot.hidden = false;
      onXChanged();
      setStatus('Geladen: ' + file.name, 0);
    }).catch(function (ex) { setStatus('Die Datei konnte nicht gelesen werden: ' + (ex && ex.message || ex), -1); });
  }

  // Vorauswahl Y: Kollektorstrom bzw. Diodenstrom, sonst die erste veränderliche Größe mit anderer Einheit als x
  function defaultY(d) {
    var j;
    for (j = 1; j < d.names.length; j++) if (/^(Ic|Id)\(|^I\(D/i.test(d.names[j])) return j;
    for (j = 1; j < d.names.length; j++) {
      if (d.units[j] === d.units[0]) continue;
      var mn = Infinity, mx = -Infinity;
      d.blocks.forEach(function (b) { b.rows.forEach(function (r) { mn = Math.min(mn, r[j]); mx = Math.max(mx, r[j]); }); });
      if (mx > 0 && mx - mn > 0) return j;
    }
    return 1;
  }

  function yBoxes() { return Array.prototype.slice.call(YCols.querySelectorAll('input')); }
  function selectedY() { return yBoxes().filter(function (c) { return c.checked && !c.disabled; }).map(function (c) { return +c.dataset.col; }); }

  function onXChanged() {
    suppress = true;
    var xc = XCol.selectedIndex;
    yBoxes().forEach(function (cb) { var isX = +cb.dataset.col === xc; if (isX) cb.checked = false; cb.disabled = isX; });
    if (selectedY().length === 0) { var first = yBoxes().filter(function (c) { return !c.disabled; })[0]; if (first) first.checked = true; }
    suppress = false;
    autoAxis(true, false, true);
    autoAxis(false, false, true);
    smartZoom(true);
    refresh();
  }

  // Einheit, Beschriftung und Skalierung einer Achse aus den Daten vorschlagen
  function autoAxis(isX, keepPrefix, autoLog, fixLo, fixHi) {
    if (!ds) return;
    var cols = isX ? [XCol.selectedIndex] : selectedY();
    if (cols.length === 0 || cols[0] < 0) return;
    var unitBox = isX ? XUnit : YUnit, logBox = isX ? XLog : YLog, unit = ds.units[cols[0]];
    var min = Infinity, max = -Infinity, minPos = Infinity, maxAbs = 0;
    ds.blocks.forEach(function (b) {
      b.rows.forEach(function (r) {
        cols.forEach(function (c) {
          var v = r[c];
          if (v < min) min = v; if (v > max) max = v; if (Math.abs(v) > maxAbs) maxAbs = Math.abs(v);
          if (v > 0 && v < minPos) minPos = v;
        });
      });
    });
    if (fixLo !== undefined) { min = fixLo; max = fixHi; maxAbs = Math.max(Math.abs(fixLo), Math.abs(fixHi)); }

    if (autoLog) logBox.checked = unit === 'Hz' && minPos < Infinity && min > 0 && max / minPos >= 100;
    var log = logBox.checked;
    var prefix = keepPrefix && unitBox.selectedIndex >= 0 && L.canPrefix(unit) ? unitBox.selectedIndex
      : log ? L.NONE : L.autoPrefix(unit, maxAbs);
    if (!keepPrefix && !log && prefix > 0 && L.canPrefix(unit)) {
      // gerundetes Achsenende 1000 mA -> lieber 1 A
      var t = L.nice(min / L.FACTOR[prefix], max / L.FACTOR[prefix]);
      if (Math.max(Math.abs(t.min), Math.abs(t.max)) >= 1000 - 1e-9) prefix--;
    }
    unitBox.innerHTML = '';
    if (L.canPrefix(unit)) { L.PREFIX.forEach(function (p) { unitBox.add(new Option(p + unit)); }); unitBox.selectedIndex = prefix; }
    else { unitBox.add(new Option(unit.length > 0 ? unit : '–')); unitBox.selectedIndex = 0; prefix = L.NONE; }
    unitBox.disabled = !L.canPrefix(unit);

    var ax = new L.Axis({ unit: unit, prefix: prefix });
    var sym = L.symbol(ds.names[cols[0]], unit);
    (isX ? XLabel : YLabel).value = ax.unitText().length > 0 ? sym + ' in ' + ax.unitText() : sym;

    var f = ax.factor(), tMin = isX ? XMin : YMin, tMax = isX ? XMax : YMax, tStep = isX ? XStep : YStep;
    if (log) {
      if (minPos === Infinity) { logBox.checked = false; log = false; }
      else {
        tMin.value = L.fmt(Math.pow(10, Math.floor(Math.log10(minPos / f) + 1e-9)));
        tMax.value = L.fmt(Math.pow(10, Math.ceil(Math.log10(max / f) - 1e-9)));
        tStep.value = '';
      }
    }
    if (!log) {
      var n = L.nice(min / f, max / f);
      tMin.value = L.fmt(n.min); tMax.value = L.fmt(n.max); tStep.value = L.fmt(n.step);
    }
    tStep.disabled = log;
  }

  // Dioden/LEDs: Durchlassbereich zeigen, mit Pmax auf den zulässigen Bereich zoomen
  function smartZoom(onLoad) {
    if (!ds || ds.blocks.length !== 1) return;
    var ys = selectedY(), xc = XCol.selectedIndex;
    if (ys.length !== 1 || xc < 0 || ds.units[xc] !== 'V' || ds.units[ys[0]] !== 'A') return;
    var yc = ys[0], rows = ds.blocks[0].rows;
    var sorted = rows.filter(function (r) { return r[xc] > 0; }).sort(function (a, b) { return a[xc] - b[xc]; });
    var last = rows.reduce(function (m, r) { return r[xc] >= m[xc] ? r : m; }, rows[0]);
    var xmax = last[xc], yEnd = last[yc];
    var rev = 0, dead = 0;
    rows.forEach(function (r) {
      if (r[xc] <= 0) rev = Math.max(rev, Math.abs(r[yc]));
      else if (r[yc] < 0.01 * yEnd) dead = Math.max(dead, r[xc]);
    });
    // Diode/LED: sperrt rückwärts und leitet vorwärts erst nach einem "toten" Spannungsbereich
    if (!(yEnd > 0) || rev > 0.01 * yEnd || dead < 0.08 * xmax) return;

    var yTop = yEnd, pm = L.tryParse(PmaxBox.value);
    if (pm !== null && pm > 0) {
      var hit = sorted.find(function (r) { return r[xc] * r[yc] >= pm; });
      if (hit) yTop = Math.min(yEnd, 2 * hit[yc]);   // Schnittpunkt mit der Hyperbel liegt bei halber Höhe
    }
    var top = sorted.find(function (r) { return r[yc] >= yTop * 0.999; });
    var xTop = top ? Math.min(xmax, top[xc] * 1.1) : xmax;

    suppress = true;
    autoAxis(true, false, false, 0, xTop);
    autoAxis(false, false, false, 0, yTop);
    suppress = false;
  }

  function num(tb, allowEmpty) {
    var v = L.tryParse(tb.value), ok = v !== null || (allowEmpty && tb.value.trim().length === 0);
    tb.classList.toggle('err', !ok);
    return ok ? v : undefined;
  }

  function readAxis(isX, col, e) {
    var a = new L.Axis({ unit: ds.units[col], label: (isX ? XLabel : YLabel).value.trim(), log: (isX ? XLog : YLog).checked });
    var ub = isX ? XUnit : YUnit, n = isX ? 'X' : 'Y';
    a.prefix = L.canPrefix(a.unit) && ub.selectedIndex >= 0 ? ub.selectedIndex : L.NONE;
    var mn = num(isX ? XMin : YMin, false), mx = num(isX ? XMax : YMax, false), st = a.log ? 1 : num(isX ? XStep : YStep, false);
    (isX ? XStep : YStep).classList.toggle('err', !a.log && st === undefined);
    if (mn === undefined || mx === undefined || st === undefined) { e.err = e.err || 'Bitte gültige Zahlen für die ' + n + '-Achse eingeben.'; return a; }
    a.min = mn; a.max = mx; a.step = st;
    if (a.max <= a.min) e.err = e.err || 'Das Maximum der ' + n + '-Achse muss größer als das Minimum sein.';
    else if (a.log && a.min <= 0) e.err = e.err || 'Eine logarithmische ' + n + '-Achse braucht ein Minimum größer 0.';
    else if (!a.log && (a.step <= 0 || (a.max - a.min) / a.step > 200)) e.err = e.err || 'Der Hauptschritt der ' + n + '-Achse ist zu klein.';
    return a;
  }

  function refresh() {
    if (!ds || suppress) return;
    var e = { err: null }, ys = selectedY();
    var p = { ds: ds, xCol: XCol.selectedIndex, yCols: ys, pmax: NaN };
    p.X = readAxis(true, p.xCol, e);
    if (ys.length === 0) e.err = e.err || 'Bitte mindestens eine Größe für die Y-Achse auswählen.';
    else p.Y = readAxis(false, ys[0], e);
    var pm = num(PmaxBox, true);
    if (pm === undefined) e.err = e.err || 'Pmax ist keine gültige Zahl.';
    else if (pm !== null) { if (pm > 0) p.pmax = pm; else { PmaxBox.classList.add('err'); e.err = e.err || 'Pmax muss größer 0 sein.'; } }
    p.title = TitleBox.value.trim();
    p.markerSize = PointSize.selectedIndex + 2;
    p.minorGrid = MinorGrid.checked; p.legend = LegendBox.checked; p.tangent = TangentBox.checked;
    p.thin = [0, 0.007, 0.013, 0.022][Math.max(0, Density.selectedIndex)];
    if (!e.err) e.err = L.limits(ds, ys.length, p.pmax, p.tangent);

    if (e.err) { setStatus(e.err, -1); plan = null; BtnCreate.disabled = true; return; }
    L.build(p);
    plan = p;
    ExtraInfo.textContent = p.info.trim();
    ExtraInfo.hidden = p.info.length === 0;
    draw();
    BtnCreate.disabled = false;
    if (Status.className === 'bad') setStatus('Bereit: ' + ds.fileName, 0);
  }

  // ---------- Ereignisse ----------
  XCol.addEventListener('change', function () { if (!suppress) onXChanged(); });
  XUnit.addEventListener('change', function () { autoAxis(true, true, false); refresh(); });
  YUnit.addEventListener('change', function () { autoAxis(false, true, false); refresh(); });
  XLog.addEventListener('change', function () { autoAxis(true, true, false); refresh(); });
  YLog.addEventListener('change', function () { autoAxis(false, true, false); refresh(); });
  $('XAuto').addEventListener('click', function () { autoAxis(true, false, true); smartZoom(false); refresh(); });
  $('YAuto').addEventListener('click', function () { autoAxis(false, false, true); smartZoom(false); refresh(); });
  PmaxBox.addEventListener('input', function () { smartZoom(false); refresh(); });
  [TitleBox, XLabel, XMin, XMax, XStep, YLabel, YMin, YMax, YStep].forEach(function (tb) { tb.addEventListener('input', refresh); });
  [MinorGrid, LegendBox, TangentBox, PointSize, Density].forEach(function (c) { c.addEventListener('change', refresh); });

  BtnCreate.addEventListener('click', function () {
    if (!plan) return;
    var bytes;
    try { bytes = L.buildXlsx(plan); }
    catch (ex) { setStatus('Fehler beim Erstellen: ' + ex.message, -1); return; }
    var name = ds.fileName.replace(/\.[^.]*$/, '') + '.xlsx';
    var type = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
    // iPad/iPhone: über das Teilen-Menü speichern („In Dateien sichern“, Excel …); ein Download bleibt in der App sonst in der Vorschau hängen
    if (ios && navigator.canShare) {
      var file = new File([bytes], name, { type: type });
      if (navigator.canShare({ files: [file] })) {
        navigator.share({ files: [file] }).then(function () { setStatus('Erstellt: ' + name, 1); }, function (ex) {
          if (ex && ex.name === 'AbortError') setStatus('Speichern abgebrochen.', 0);
          else setStatus('Teilen nicht möglich: ' + (ex && ex.message || ex), -1);
        });
        return;
      }
    }
    var url = URL.createObjectURL(new Blob([bytes], { type: type }));
    var a = document.createElement('a'); a.href = url; a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 10000);
    setStatus('Erstellt: ' + name + ' – liegt in Ihren Downloads.', 1);
  });

  // ---------- Vorschau, so nah wie möglich am späteren Excel-Diagramm ----------
  var FONT = '"Segoe UI Variable Text", "Segoe UI", system-ui, -apple-system, Roboto, Arial, sans-serif';
  new ResizeObserver(function () { draw(); }).observe(Plot.parentElement);

  function draw() {
    var p = plan; if (!p || Plot.hidden) return;
    var host = Plot.parentElement;
    var W = host.clientWidth - 20, H = host.clientHeight - 20, dpr = window.devicePixelRatio || 1;
    Plot.style.width = W + 'px'; Plot.style.height = H + 'px';
    Plot.width = Math.round(W * dpr); Plot.height = Math.round(H * dpr);
    var c = Plot.getContext('2d');
    c.setTransform(dpr, 0, 0, dpr, 0, 0);
    c.fillStyle = '#fff'; c.fillRect(0, 0, W, H);
    if (W < 220 || H < 180) return;
    function font(sz, bold) { c.font = (bold ? '600 ' : '') + sz + 'px ' + FONT; }
    function tw(s, sz, bold) { font(sz, bold); return c.measureText(s).width; }
    c.textBaseline = 'middle';

    var top = 14;
    if (p.title.length > 0) {
      font(17, true); c.fillStyle = '#1F2937';
      var t = p.title, w = c.measureText(t).width;
      while (w > W - 40 && t.length > 1) { t = t.slice(0, -2) + '…'; w = c.measureText(t).width; }
      c.fillText(t, Math.max(20, (W - w) / 2), top + 12);
      top += 23 + 14;
    } else top += 10;

    // Legende unten, mehrzeilig
    var legend = p.showLegend ? p.all() : [], rows = [], cur = [], rowW = 0, maxRowW = W - 60;
    legend.forEach(function (s) {
      var iw = 22 + tw(s.name, 12) + 18;
      if (cur.length > 0 && rowW + iw > maxRowW) { rows.push(cur); cur = []; rowW = 0; }
      cur.push(s); rowW += iw;
    });
    if (cur.length > 0) rows.push(cur);
    var legendH = rows.length > 0 ? rows.length * 20 + 10 : 0;

    var xt = p.X.majorTicks(), yt = p.Y.majorTicks(), yLabW = 0;
    yt.forEach(function (v) { yLabW = Math.max(yLabW, tw(p.Y.label4(v), 12)); });
    var hasXT = p.X.label.length > 0, hasYT = p.Y.label.length > 0;
    var Lm = 16 + (hasYT ? 24 : 0) + yLabW + 8, Rm = 28, Bm = 10 + 18 + (hasXT ? 26 : 0) + legendH;
    var pa = { l: Lm, t: top, w: Math.max(20, W - Lm - Rm), h: Math.max(20, H - top - Bm) };
    pa.r = pa.l + pa.w; pa.b = pa.t + pa.h;

    var x0 = p.X.tr(p.X.min), x1 = p.X.tr(p.X.max), y0 = p.Y.tr(p.Y.min), y1 = p.Y.tr(p.Y.max);
    function MX(v) { return pa.l + (p.X.tr(v) - x0) / (x1 - x0) * pa.w; }
    function MY(v) { return pa.b - (p.Y.tr(v) - y0) / (y1 - y0) * pa.h; }
    function line(xa, ya, xb, yb, col, wd) { c.strokeStyle = col; c.lineWidth = wd; c.beginPath(); c.moveTo(xa, ya); c.lineTo(xb, yb); c.stroke(); }
    function crisp(v) { return Math.round(v) + 0.5; }

    if (p.minorGrid) {
      p.X.minorTicks().forEach(function (v) { line(crisp(MX(v)), pa.t, crisp(MX(v)), pa.b, '#EEF0F3', 1); });
      p.Y.minorTicks().forEach(function (v) { line(pa.l, crisp(MY(v)), pa.r, crisp(MY(v)), '#EEF0F3', 1); });
    }
    font(12); c.fillStyle = '#4B5563';
    xt.forEach(function (v) {
      var x = MX(v); line(crisp(x), pa.t, crisp(x), pa.b, '#DCDFE4', 1);
      var s = p.X.label4(v); c.fillText(s, x - c.measureText(s).width / 2, pa.b + 14);
    });
    yt.forEach(function (v) {
      var y = MY(v); line(pa.l, crisp(y), pa.r, crisp(y), '#DCDFE4', 1);
      var s = p.Y.label4(v); c.fillText(s, pa.l - 8 - c.measureText(s).width, y);
    });

    // Achsen schneiden sich wie in Excel bei 0, sonst am Rand
    var ax = (!p.X.log && p.X.min < 0 && p.X.max > 0) ? 0 : p.X.min;
    var ay = (!p.Y.log && p.Y.min < 0 && p.Y.max > 0) ? 0 : p.Y.min;
    line(crisp(MX(ax)), pa.t, crisp(MX(ax)), pa.b, '#6B7280', 1.2);
    line(pa.l, crisp(MY(ay)), pa.r, crisp(MY(ay)), '#6B7280', 1.2);

    c.fillStyle = '#1F2937';
    if (hasXT) { font(13, true); c.fillText(p.X.label, pa.l + (pa.w - c.measureText(p.X.label).width) / 2, pa.b + 38); }
    if (hasYT) {
      font(13, true);
      c.save(); c.translate(14 + 9, pa.t + pa.h / 2); c.rotate(-Math.PI / 2);
      c.fillText(p.Y.label, -c.measureText(p.Y.label).width / 2, 0); c.restore();
    }

    var r = Math.max(1.1, p.markerSize * 0.62);
    c.save(); c.beginPath(); c.rect(pa.l - r, pa.t - r, pa.w + 2 * r, pa.h + 2 * r); c.clip();
    p.all().forEach(function (s) {
      if (s.isLine) { line(MX(s.x[0]), MY(s.y[0]), MX(s.x[1]), MY(s.y[1]), s.color, 2.2); return; }
      c.fillStyle = s.color; c.beginPath();
      var stride = Math.max(1, Math.floor(s.x.length / 6000));
      for (var i = 0; i < s.x.length; i += stride) {
        var x = MX(s.x[i]), y = MY(s.y[i]);
        if (isNaN(x) || isNaN(y) || x < pa.l - r || x > pa.r + r || y < pa.t - r || y > pa.b + r) continue;
        c.moveTo(x + r, y); c.arc(x, y, r, 0, 2 * Math.PI);
      }
      c.fill();
    });
    c.restore();

    var ly = H - legendH + 4;
    font(12);
    rows.forEach(function (row) {
      var w = row.reduce(function (sum, s) { return sum + 22 + c.measureText(s.name).width + 18; }, 0) - 18, lx = (W - w) / 2;
      row.forEach(function (s) {
        if (s.isLine) line(lx, ly + 9, lx + 16, ly + 9, s.color, 2.2);
        else { c.fillStyle = s.color; c.beginPath(); c.arc(lx + 8, ly + 9, 4, 0, 2 * Math.PI); c.fill(); }
        c.fillStyle = '#4B5563'; c.fillText(s.name, lx + 22, ly + 9);
        lx += 22 + c.measureText(s.name).width + 18;
      });
      ly += 20;
    });
  }
})();
