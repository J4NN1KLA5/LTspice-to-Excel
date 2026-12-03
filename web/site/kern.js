// LTspice to Excel (Web) – Rechenkern: Einlesen, Achsen, Auswertung, Excel-Datei
// Copyright (c) 2026 J4NN1KLA5 – Lizenz: AGPL-3.0
// Übertragen aus der Windows-Fassung (LTspiceToExcel.cs), Verhalten bewusst gleich gehalten.
(function (root) {
  'use strict';

  // ---------- Zahlen und Einheiten ----------
  var PREFIX = ['G', 'M', 'k', '', 'm', 'µ', 'n', 'p'];
  var FACTOR = [1e9, 1e6, 1e3, 1, 1e-3, 1e-6, 1e-9, 1e-12];
  var NONE = 3;
  var SCALABLE = ['V', 'A', 's', 'Hz', 'W', 'Ω'];
  var FLOAT = /^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/;

  function canPrefix(u) { return SCALABLE.indexOf(u) >= 0; }

  // Zahl mit deutschem Komma, ohne Tausenderpunkte
  function de(v, maxDec) {
    return v.toLocaleString('de-DE', { useGrouping: false, maximumFractionDigits: maxDec });
  }
  function fixed(v, d) { var s = v.toFixed(d).replace('.', ','); return /^-0(,0*)?$/.test(s) ? s.substring(1) : s; }
  function g(v, digits) { return de(parseFloat(v.toPrecision(digits)), 20); }

  function fmt(v) {
    if (Math.abs(v) < 1e-300) return '0';
    return de(Math.round(v * 1e9) / 1e9, 9);
  }

  function tryParse(s) {
    s = String(s == null ? '' : s).trim().replace(/ /g, '').replace(',', '.');
    if (!FLOAT.test(s)) return null;
    var v = Number(s);
    return isFinite(v) ? v : null;
  }

  function guess(name, idx) {
    var n = name.trim(), l = n.toLowerCase();
    if (idx === 0) {
      if (l === 'time') return 's';
      if (l.indexOf('freq') === 0) return 'Hz';
      if (l === 'temp' || l === 'temperature') return '°C';
    }
    if (/^I[a-z]*\(/i.test(n)) return 'A';
    if (/^V[a-z]*\(/i.test(n)) return 'V';
    // erste Spalte beim DC-Sweep ist der Name der Quelle, z. B. V1 oder I1
    if (idx === 0 && /^V\w*$/i.test(n)) return 'V';
    if (idx === 0 && /^I\w*$/i.test(n)) return 'A';
    return '';
  }

  // Formelzeichen für die Achsenbeschriftung, z. B. V(n001) -> U(n001)
  function symbol(name, unit) {
    var n = name.trim();
    if (unit === 's' && n.toLowerCase() === 'time') return 't';
    if (unit === 'Hz') return 'f';
    if (unit === '°C') return 'ϑ';
    if (unit === 'V') {
      if (/^V\(/i.test(n)) return 'U' + n.substring(1);
      if (n.indexOf('(') < 0) return 'U(' + n + ')';
    }
    if (unit === 'A' && n.indexOf('(') < 0) return 'I(' + n + ')';
    return n;
  }

  // "I1=25µ" -> "I1 = 25 µA" (Einheit aus dem Anfangsbuchstaben des Parameters)
  function stepTitle(t) {
    var m = /^(\w+)\s*=\s*([-+]?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?)\s*(meg|[fpnuµmkg])?$/i.exec(t);
    if (!m) return t;
    var name = m[1], lp = (m[3] || '').toLowerCase();
    var p = lp === 'meg' ? 'M' : lp === 'u' || lp === 'µ' ? 'µ' : lp === 'g' ? 'G' : lp;
    var c0 = name[0].toUpperCase();
    var unit = c0 === 'I' ? 'A' : c0 === 'V' ? 'V' : c0 === 'R' ? 'Ω' : c0 === 'C' ? 'F' : c0 === 'L' ? 'H' : '';
    return name + ' = ' + g(Number(m[2]), 6) + (p.length + unit.length > 0 ? ' ' + p + unit : '');
  }

  function autoPrefix(unit, maxAbs) {
    if (!canPrefix(unit) || !(maxAbs > 0)) return NONE;
    var best = FACTOR.length - 1;
    for (var i = 0; i < FACTOR.length; i++) if (maxAbs / FACTOR[i] >= 1 - 1e-9) { best = i; break; }
    if (unit === 's' && best < NONE) best = NONE;
    if (unit !== 'Hz' && best < 2) best = 2;
    return best;
  }

  // Schöne Achsengrenzen mit Schritten 1/2/2,5/5
  function nice(lo, hi) {
    var span = hi - lo;
    // winzige Ausreißer um 0 (z. B. Sperrstrom) nicht als eigenen Bereich zeigen
    if (lo < 0 && -lo < 0.01 * span) lo = 0;
    if (hi > 0 && hi < 0.01 * span) hi = 0;
    if (lo > 0 && lo < 0.5 * (hi - lo)) lo = 0;
    if (hi < 0 && -hi < 0.5 * (hi - lo)) hi = 0;
    if (!(hi > lo)) { var d = Math.abs(lo) > 0 ? Math.abs(lo) * 0.1 : 1; lo -= d; hi += d; }
    var raw = (hi - lo) / 8, mag = Math.pow(10, Math.floor(Math.log10(raw))), r = raw / mag;
    var n = r <= 1 ? 1 : r <= 2 ? 2 : r <= 2.5 ? 2.5 : r <= 5 ? 5 : 10;
    var step = n * mag;
    return { min: Math.floor(lo / step + 1e-9) * step, max: Math.ceil(hi / step - 1e-9) * step, step: step };
  }

  // ---------- Einlesen ----------
  // LTspice schreibt je nach Version ANSI, UTF-8 oder UTF-16
  function decode(b) {
    if (b.length >= 2 && b[0] === 0xFF && b[1] === 0xFE) return new TextDecoder('utf-16le').decode(b.subarray(2));
    if (b.length >= 2 && b[0] === 0xFE && b[1] === 0xFF) return new TextDecoder('utf-16be').decode(b.subarray(2));
    if (b.length >= 3 && b[0] === 0xEF && b[1] === 0xBB && b[2] === 0xBF) return new TextDecoder('utf-8').decode(b.subarray(3));
    if (b.length >= 4 && b[1] === 0 && b[3] === 0) return new TextDecoder('utf-16le').decode(b);
    try { return new TextDecoder('utf-8', { fatal: true }).decode(b); }
    catch (e) { return new TextDecoder('windows-1252').decode(b); }
  }

  // eine Zahl mit Dezimalkomma ("0,5"); LTspice-Komplexwerte haben dagegen immer Punkt und Exponent
  var DEC_COMMA = /^[-+]?\d*,\d+([eE][-+]?\d+)?$/;
  // Namen aus der Datei: Steuerzeichen raus, Länge begrenzen (Excel-Zellen und Legenden)
  function clean(s) {
    s = String(s).replace(/[\u0000-\u001F\u007F]/g, ' ').trim();
    return s.length > 120 ? s.substring(0, 120) + '…' : s;
  }

  function split(line) {
    line = line.trim();
    if (line.indexOf('\t') >= 0) return line.split('\t').map(function (s) { return s.trim(); }).filter(function (s) { return s.length > 0; });
    return line.split(/\s+/);
  }

  function parse(bytes, fileName) {
    var text = decode(bytes);
    var lines = text.split(/[\r\n]+/).filter(function (l) { return l.trim().length > 0; });
    if (lines.length < 2) throw new Error('Die Datei enthält keine Messwerte.');
    var head = split(lines[0]);
    if (head.length < 2) throw new Error('Die Datei braucht mindestens zwei Spalten (z. B. Spannung und Strom).');

    var h0 = head[0].toLowerCase();
    var ds = {
      fileName: fileName,
      analysis: h0 === 'time' ? 'Transient-Analyse' : h0.indexOf('freq') === 0 ? 'AC-Analyse (Frequenzgang)' : 'DC-Sweep',
      names: [], units: [], blocks: []
    };
    var cur = null, complex = null, num = /[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?/g;
    for (var i = 1; i < lines.length; i++) {
      var l = lines[i].trim();
      if (/^Step Information/i.test(l)) {
        var t = l.substring(l.indexOf(':') + 1).replace(/\s*\((Run|Step)[^)]*\)\s*$/i, '');
        cur = { title: clean(stepTitle(t.trim())), rows: [] };
        ds.blocks.push(cur);
        continue;
      }
      if (!cur) { cur = { title: '', rows: [] }; ds.blocks.push(cur); }

      var f = split(l);
      if (f.length !== head.length)
        throw new Error('Zeile ' + (i + 1) + ' hat ' + f.length + ' statt ' + head.length + ' Werte: ' + l);

      if (!complex) {
        // AC-Analysen liefern komplexe Werte: "(-3dB,-45°)" oder "Re,Im" -> Betrag in dB und Phase in °
        complex = f.map(function (v) { return v[0] === '(' || (v.indexOf(',') >= 0 && !DEC_COMMA.test(v)); });
        for (var j = 0; j < head.length; j++) {
          if (complex[j]) {
            ds.names.push(clean('Betrag ' + head[j])); ds.units.push('dB');
            ds.names.push(clean('Phase ' + head[j])); ds.units.push('°');
          } else { ds.names.push(clean(head[j])); ds.units.push(guess(head[j], j)); }
        }
      }

      var row = [];
      for (var k = 0; k < f.length; k++) {
        if (complex[k]) {
          var m = f[k].match(num);
          if (!m || m.length < 2) throw new Error('Zeile ' + (i + 1) + ": '" + f[k] + "' ist kein komplexer Wert.");
          var a = Number(m[0]), b = Number(m[1]);
          if (!isFinite(a) || !isFinite(b)) throw new Error('Zeile ' + (i + 1) + ": '" + f[k] + "' ist kein gültiger Wert.");
          if (/dB/i.test(f[k])) { row.push(a, b); }
          else { row.push(20 * Math.log10(Math.sqrt(a * a + b * b)), Math.atan2(b, a) * 180 / Math.PI); }
        } else {
          var sv = DEC_COMMA.test(f[k]) ? f[k].replace(',', '.') : f[k];   // z. B. aus Excel mit Dezimalkomma gespeichert
          if (!FLOAT.test(sv) || !isFinite(Number(sv))) throw new Error('Zeile ' + (i + 1) + ": '" + f[k] + "' ist keine Zahl.");
          row.push(Number(sv));
        }
      }
      cur.rows.push(row);
    }
    ds.blocks = ds.blocks.filter(function (b) { return b.rows.length > 0; });
    if (ds.blocks.length === 0) throw new Error('Die Datei enthält keine Messwerte.');
    ds.pointCount = ds.blocks.reduce(function (s, b) { return s + b.rows.length; }, 0);
    return ds;
  }

  // ---------- Achse ----------
  function Axis(o) {
    this.unit = ''; this.prefix = NONE; this.label = ''; this.min = 0; this.max = 1; this.step = 1; this.log = false;
    for (var k in o) this[k] = o[k];
  }
  Axis.prototype.factor = function () { return canPrefix(this.unit) ? FACTOR[this.prefix] : 1; };
  Axis.prototype.unitText = function () { return canPrefix(this.unit) ? PREFIX[this.prefix] + this.unit : this.unit; };
  // nur Größen mit derselben Art Einheit werden mit dem Präfix skaliert
  Axis.prototype.factorFor = function (u) { return canPrefix(u) && canPrefix(this.unit) ? this.factor() : 1; };
  Axis.prototype.unitFor = function (u) { return canPrefix(u) && canPrefix(this.unit) ? PREFIX[this.prefix] + u : u; };
  function isInt(v) { return Math.abs(v - Math.round(v)) < 1e-6 * Math.max(1, Math.abs(v)); }
  // Zahlenformat der Achsenbeschriftung als Excel-Code
  Axis.prototype.numFormat = function () {
    if (this.log) return 'General';
    for (var d = 0; d <= 9; d++) {
      var m = Math.pow(10, d);
      if (isInt(this.step * m) && isInt(this.min * m)) return d === 0 ? '0' : '0.' + '0'.repeat(d);
    }
    return '0.00';
  };
  Axis.prototype.minorDiv = function () {
    var mant = this.step / Math.pow(10, Math.floor(Math.log10(this.step)));
    return Math.abs(mant - 2) < 1e-6 ? 4 : 5;
  };
  Axis.prototype.tr = function (v) { return this.log ? (v > 0 ? Math.log10(v) : NaN) : v; };
  Axis.prototype.norm = function (v) { return (this.tr(v) - this.tr(this.min)) / (this.tr(this.max) - this.tr(this.min)); };
  Axis.prototype.majorTicks = function () {
    var t = [], v, i;
    if (this.log) {
      for (var k = Math.floor(Math.log10(this.min) + 1e-9); k <= Math.ceil(Math.log10(this.max) - 1e-9); k++) {
        v = Math.pow(10, k);
        if (v >= this.min * (1 - 1e-9) && v <= this.max * (1 + 1e-9)) t.push(v);
      }
      return t;
    }
    for (i = 0; i <= 500; i++) {
      v = this.min + i * this.step;
      if (v > this.max + this.step * 1e-6) break;
      t.push(Math.abs(v) < this.step * 1e-9 ? 0 : v);
    }
    return t;
  };
  Axis.prototype.minorTicks = function () {
    var t = [], v, i;
    if (this.log) {
      for (var k = Math.floor(Math.log10(this.min)); k <= Math.ceil(Math.log10(this.max)); k++)
        for (var m = 2; m <= 9; m++) { v = m * Math.pow(10, k); if (v > this.min && v < this.max) t.push(v); }
      return t;
    }
    var s = this.step / this.minorDiv();
    for (i = 0; i <= 2500; i++) { v = this.min + i * s; if (v > this.max + s * 1e-6) break; t.push(v); }
    return t;
  };
  Axis.prototype.label4 = function (v) {
    if (this.log) return de(v, 10);
    var f = this.numFormat(), d = f === '0' ? 0 : f.length - 2;
    return fixed(v, d);
  };

  // ---------- Diagrammplan ----------
  var PALETTE = ['#2F6FEB', '#F28C28', '#1E9E62', '#D64545', '#8B5CF6', '#0EA5A8', '#DB2777', '#6B7280', '#B45309', '#4338CA'];

  // p: ds, xCol, yCols, X, Y, title, markerSize, legend, minorGrid, tangent, pmax (NaN = keine), thin
  function build(p) {
    var ds = p.ds, X = p.X, Y = p.Y, multi = ds.blocks.length > 1, k = 0;
    p.data = []; p.hyperbel = null; p.tangentLine = null; p.us = NaN; p.tanFrom = -1; p.tanTo = -1; p.info = ''; p.thinned = false;
    var fx = X.factorFor(ds.units[p.xCol]);
    ds.blocks.forEach(function (bl) {
      p.yCols.forEach(function (yc) {
        var fy = Y.factorFor(ds.units[yc]), n = bl.rows.length;
        var s = { x: new Float64Array(n), y: new Float64Array(n) };
        for (var i = 0; i < n; i++) { s.x[i] = bl.rows[i][p.xCol] / fx; s.y[i] = bl.rows[i][yc] / fy; }
        var parts = [];
        if (multi) parts.push(bl.title);
        if (p.yCols.length > 1 || !multi) parts.push(ds.names[yc]);
        s.name = parts.join(' · ');
        s.color = PALETTE[k++ % PALETTE.length];
        p.data.push(s);
      });
    });

    var single = !multi && p.yCols.length === 1, d, i, n;
    if (!isNaN(p.pmax)) {
      if (!single || ds.units[p.xCol] !== 'V' || ds.units[p.yCols[0]] !== 'A')
        p.info += 'Leistungshyperbel geht nur bei einer einzelnen Kennlinie I über U. ';
      else {
        d = p.data[0];
        var xs = [], ys = [];
        for (i = 0; i < d.x.length; i++)
          if (d.x[i] > 0) { xs.push(d.x[i]); ys.push(p.pmax / (d.x[i] * X.factor()) / Y.factorFor('A')); }
        if (xs.length === 0) p.info += 'Für die Leistungshyperbel fehlen positive Spannungswerte. ';
        else {
          p.hyperbel = { x: xs, y: ys, color: '#F28C28', name: 'Leistungshyperbel (Pmax = ' + fmt(p.pmax) + ' W)' };
          if (p.data[0].color === p.hyperbel.color) p.hyperbel.color = '#E0712C';
        }
      }
    }

    if (p.tangent) {
      // nur bei einer Diodenkennlinie sinnvoll; bei z. B. einem Sinus wäre die Ausgleichsgerade waagerecht (U_S unsinnig, #DIV/0! in Excel)
      if (!single || ds.units[p.xCol] !== 'V' || ds.units[p.yCols[0]] !== 'A') p.info += 'Die Tangente geht nur bei einer einzelnen Kennlinie I über U. ';
      else {
        d = p.data[0]; n = d.x.length;
        // wie von Hand: Gerade an den oberen Teil der im Diagramm sichtbaren Kennlinie legen
        var visible = function (i) { return d.x[i] > 0 && d.x[i] >= X.min && d.x[i] <= X.max && d.y[i] >= Y.min && d.y[i] <= Y.max; };
        var ymax = -Infinity;
        for (i = 0; i < n; i++) if (visible(i) && d.y[i] > ymax) ymax = d.y[i];
        var a = -1, e = -1;
        for (i = 0; i < n; i++) {
          if (visible(i) && d.y[i] >= 0.5 * ymax) { if (a < 0) a = i; e = i; }
          else if (a >= 0) break;
        }
        if (a < 0 || e - a < 1 || !(ymax > 0)) p.info += 'Für die Tangente gibt es zu wenige Punkte im steilen Bereich. ';
        else {
          var sx = 0, sy = 0, sxx = 0, sxy = 0, m = e - a + 1;
          for (i = a; i <= e; i++) { sx += d.x[i]; sy += d.y[i]; sxx += d.x[i] * d.x[i]; sxy += d.x[i] * d.y[i]; }
          var slope = (m * sxy - sx * sy) / (m * sxx - sx * sx), icpt = (sy - slope * sx) / m;
          if (!(slope > 0)) p.info += 'Die Kennlinie steigt nicht an – keine Tangente möglich. ';
          else {
            p.us = -icpt / slope; p.tanFrom = a; p.tanTo = e;
            var xe = Math.min(X.max, (Y.max - icpt) / slope);   // Linie bis zum oberen Diagrammrand
            p.tangentLine = { x: [p.us, xe], y: [0, slope * xe + icpt], color: '#D62828', isLine: true, name: 'Tangente' };
            p.info += 'Schleusenspannung U_S ≈ ' + fixed(p.us, 3) + ' ' + X.unitText() +
              ' (Tangente an ' + g(d.y[a], 3) + ' bis ' + g(d.y[e], 3) + ' ' + Y.unitText() +
              '; kleinerer Strombereich auf der Y-Achse ergibt eine kleinere U_S). ';
          }
        }
      }
    }

    // erst nach Tangente/Hyperbel ausdünnen, die rechnen mit allen Messwerten
    if (p.thin > 0) {
      p.data = p.data.map(function (s) { return thinOut(p, s); });
      if (p.hyperbel) p.hyperbel = thinOut(p, p.hyperbel);
      p.thinned = true;
    }
    p.all = function () {
      var r = p.data.slice();
      if (p.hyperbel) r.push(p.hyperbel);
      if (p.tangentLine) r.push(p.tangentLine);
      return r;
    };
    p.showLegend = p.legend && p.all().length > 1;
    return p;
  }

  // Punkte so auswählen, dass sie im Diagramm gleichmäßig verteilt liegen, auch im steilen Teil der Kennlinie
  function thinOut(p, s) {
    var xs = [], ys = [], lu = 0, lv = 0, n = s.x.length, t2 = p.thin * p.thin;
    for (var i = 0; i < n; i++) {
      var u = p.X.norm(s.x[i]) * 1.5, v = p.Y.norm(s.y[i]);   // Diagramm ist ca. 1,5-mal so breit wie hoch
      if (isNaN(u) || isNaN(v)) continue;
      if (xs.length === 0 || i === n - 1 || (u - lu) * (u - lu) + (v - lv) * (v - lv) >= t2) {
        xs.push(s.x[i]); ys.push(s.y[i]); lu = u; lv = v;
      }
    }
    return { name: s.name, color: s.color, isLine: s.isLine, x: xs, y: ys };
  }

  // ---------- Excel-Datei (.xlsx) ohne Excel erzeugen ----------
  // Blatt 1 nur Diagramm, Blatt 2 alle Daten. Beide Blätter zusammen in eine andere Datei kopiert, nehmen die Bezüge mit.
  var SHEET = 'Daten', CHART_SHEET = 'Diagramm';

  function col(c) { var s = ''; while (c > 0) { var m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = (c - 1) / 26 | 0; } return s; }
  function A(r, c) { return col(c) + r; }
  function abs(r, c) { return '$' + col(c) + '$' + r; }
  function rg(r1, c1, r2, c2) { return A(r1, c1) + ':' + A(r2, c2); }
  function absRg(sheet, r1, c1, r2, c2) { return "'" + sheet + "'!" + abs(r1, c1) + ':' + abs(r2, c2); }
  function headTxt(name, unit) { return unit.length > 0 ? name + ' in ' + unit : name; }
  function esc(s) { return String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function numStr(v) { return isFinite(v) ? String(v).toUpperCase() : '0'; }

  // Tabellenblatt als Sammlung von Zellen
  function Sheet() { this.rows = {}; this.maxRow = 0; }
  Sheet.prototype.set = function (r, c, cell) {
    (this.rows[r] || (this.rows[r] = {}))[c] = cell;
    if (r > this.maxRow) this.maxRow = r;
  };
  Sheet.prototype.num = function (r, c, v, s) { this.set(r, c, { n: v, s: s || 0 }); };
  Sheet.prototype.str = function (r, c, v, s) { this.set(r, c, { t: v, s: s || 0 }); };
  Sheet.prototype.fml = function (r, c, f, v, s) { this.set(r, c, { f: f, n: v, s: s || 0 }); };
  Sheet.prototype.bold = function (r1, c1, r2, c2) {
    for (var r = r1; r <= r2; r++) for (var c = c1; c <= c2; c++) {
      var cell = this.rows[r] && this.rows[r][c];
      if (cell) { if (!cell.s) cell.s = 1; } else this.set(r, c, { s: 1 });
    }
  };
  Sheet.prototype.xml = function (o) {
    var out = [];
    out.push('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">');
    out.push('<sheetViews><sheetView workbookViewId="0"' + (o.selected ? ' tabSelected="1"' : '') + '><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>');
    out.push('<sheetFormatPr defaultRowHeight="15"/>');
    if (o.cols) out.push('<cols>' + o.cols.map(function (c) { return '<col min="' + c[0] + '" max="' + c[1] + '" width="' + c[2] + '" customWidth="1"/>'; }).join('') + '</cols>');
    out.push('<sheetData>');
    var keys = Object.keys(this.rows).map(Number).sort(function (a, b) { return a - b; });
    for (var ki = 0; ki < keys.length; ki++) {
      var r = keys[ki], cells = this.rows[r];
      out.push('<row r="' + r + '">');
      var cs = Object.keys(cells).map(Number).sort(function (a, b) { return a - b; });
      for (var j = 0; j < cs.length; j++) {
        var c = cs[j], cell = cells[c], ref = A(r, c), st = cell.s ? ' s="' + cell.s + '"' : '';
        if (cell.f !== undefined) out.push('<c r="' + ref + '"' + st + '><f>' + esc(cell.f) + '</f><v>' + numStr(cell.n) + '</v></c>');
        else if (cell.t !== undefined) out.push('<c r="' + ref + '"' + st + ' t="inlineStr"><is><t xml:space="preserve">' + esc(cell.t) + '</t></is></c>');
        else if (cell.n !== undefined) out.push('<c r="' + ref + '"' + st + '><v>' + numStr(cell.n) + '</v></c>');
        else out.push('<c r="' + ref + '"' + st + '/>');
      }
      out.push('</row>');
    }
    out.push('</sheetData>');
    if (o.drawing) out.push('<drawing r:id="rId1"/>');
    out.push('</worksheet>');
    return out.join('');
  };

  function buildXlsx(p) {
    var ds = p.ds, multi = ds.blocks.length > 1, head = multi ? 2 : 1, ny = p.yCols.length, width = 1 + ny;
    var fx = p.X.factorFor(ds.units[p.xCol]);
    var ws = new Sheet(), refs = [];
    var x0 = ds.blocks[0].rows.map(function (r) { return r[p.xCol] / fx; });

    // Messwerte: je Simulationslauf ein Spaltenblock (x, y1, y2 ...)
    var c0 = 1;
    ds.blocks.forEach(function (bl, b) {
      var n = bl.rows.length;
      if (multi) ws.str(1, c0, bl.title, 2);
      ws.str(head, c0, headTxt(ds.names[p.xCol], p.X.unitFor(ds.units[p.xCol])), 1);
      for (var j = 0; j < ny; j++) ws.str(head, c0 + 1 + j, headTxt(ds.names[p.yCols[j]], p.Y.unitFor(ds.units[p.yCols[j]])), 1);
      for (var i = 0; i < n; i++) {
        ws.num(head + 1 + i, c0, bl.rows[i][p.xCol] / fx);
        for (j = 0; j < ny; j++) ws.num(head + 1 + i, c0 + 1 + j, bl.rows[i][p.yCols[j]] / p.Y.factorFor(ds.units[p.yCols[j]]));
      }
      for (j = 0; j < ny; j++)
        refs[b * ny + j] = { x: absRg(SHEET, head + 1, c0, head + n, c0), y: absRg(SHEET, head + 1, c0 + 1 + j, head + n, c0 + 1 + j) };
      c0 += width + 1;
    });
    var lastCol = c0 - 2, lastRow = head + ds.blocks[0].rows.length;

    // Auswertung: Imax = Pmax / U mit absolutem Bezug auf die Pmax-Zelle
    var extra = width + 1, hRef = null, tRef = null, c, i, hyp = null;
    if (p.hyperbel) {
      c = extra;
      ws.str(1, c, headTxt('Imax', p.Y.unitFor('A')), 1);
      ws.str(1, c + 1, 'Pmax=Ptot in W', 1);
      ws.num(1, c + 2, p.pmax, 1);
      var r0 = -1;
      for (i = 0; i < x0.length; i++) if (x0[i] > 0) { r0 = head + 1 + i; break; }
      var xf = p.X.factor(), yf = p.Y.factorFor('A');
      var fxs = xf === 1 ? '' : '*' + numStr(xf), fys = yf === 1 ? '' : '/' + numStr(yf);
      for (var r = r0; r <= lastRow; r++)
        if (x0[r - head - 1] > 0) ws.fml(r, c, abs(1, c + 2) + '/(' + A(r, 1) + fxs + ')' + fys, p.pmax / (x0[r - head - 1] * xf) / yf);
      hRef = { x: absRg(SHEET, r0, 1, lastRow, 1), y: absRg(SHEET, r0, c, lastRow, c) };
      hyp = { ref: abs(1, c + 2), fxs: fxs, fys: fys, xf: xf, yf: yf };
      lastCol = Math.max(lastCol, c + 2);
      extra = c + 4;
    }

    // Auswertung: Schleusenspannung aus Ausgleichsgerade, Rechnung in Excel nachvollziehbar
    if (p.tangentLine) {
      c = extra;
      var a = head + 1 + p.tanFrom, b2 = head + 1 + p.tanTo;
      var ry = rg(a, 2, b2, 2), rx = rg(a, 1, b2, 1);
      ws.str(1, c, headTxt('U_S (Schleusenspannung)', p.X.unitText()), 1);
      ws.fml(1, c + 1, '-INTERCEPT(' + ry + ',' + rx + ')/SLOPE(' + ry + ',' + rx + ')', p.us, 3);
      ws.str(2, c, 'Tangente aus Zeilen', 1);
      ws.str(2, c + 1, a + ' bis ' + b2, 1);
      ws.str(4, c, 'Tangente x', 1);
      ws.str(4, c + 1, 'Tangente y', 1);
      ws.num(5, c, p.tangentLine.x[0]); ws.num(5, c + 1, p.tangentLine.y[0]);
      ws.num(6, c, p.tangentLine.x[1]); ws.num(6, c + 1, p.tangentLine.y[1]);
      ws.bold(1, c, 4, c + 1);
      tRef = { x: absRg(SHEET, 5, c, 6, c), y: absRg(SHEET, 5, c + 1, 6, c + 1) };
      lastCol = Math.max(lastCol, c + 1);
    }

    // Datenquellen der Diagrammreihen; ausgedünnte Punkte stehen auf demselben Blatt rechts neben allen Messwerten
    var series = [], cols = [[1, lastCol, multi ? 13 : 16]];
    if (p.thinned) {
      var tc = lastCol + 2;
      ws.str(1, tc, 'Gleichmäßig ausgedünnte Punkte für das Diagramm (alle Messwerte stehen links).');
      var plotted = p.data.slice();
      if (p.hyperbel) plotted.push(p.hyperbel);
      c = tc;
      plotted.forEach(function (s) {
        var n = s.x.length;
        ws.str(3, c, s.name, 1);
        ws.str(4, c, headTxt('x', p.X.unitText()), 1);
        ws.str(4, c + 1, headTxt('y', p.Y.unitText()), 1);
        for (var i = 0; i < n; i++) {
          ws.num(5 + i, c, s.x[i]);
          // Hyperbel bleibt mit der Pmax-Zelle verknüpft, auch wenn ausgedünnt
          if (s === p.hyperbel && hyp) ws.fml(5 + i, c + 1, hyp.ref + '/(' + A(5 + i, c) + hyp.fxs + ')' + hyp.fys, s.y[i]);
          else ws.num(5 + i, c + 1, s.y[i]);
        }
        series.push({ s: s, x: absRg(SHEET, 5, c, 4 + n, c), y: absRg(SHEET, 5, c + 1, 4 + n, c + 1) });
        c += 3;
      });
      cols.push([tc, c - 2, 12]);
    } else {
      p.data.forEach(function (s, i) { series.push({ s: s, x: refs[i].x, y: refs[i].y }); });
      if (hRef) series.push({ s: p.hyperbel, x: hRef.x, y: hRef.y });
    }
    if (tRef) series.push({ s: p.tangentLine, x: tRef.x, y: tRef.y });

    var files = {};
    files['xl/worksheets/sheet1.xml'] = new Sheet().xml({ selected: true, drawing: true });
    files['xl/worksheets/sheet2.xml'] = ws.xml({ cols: cols });
    files['xl/worksheets/_rels/sheet1.xml.rels'] = rels([['rId1', 'drawing', '../drawings/drawing1.xml']]);
    files['xl/drawings/drawing1.xml'] = drawingXml(1);
    files['xl/drawings/_rels/drawing1.xml.rels'] = rels([['rId1', 'chart', '../charts/chart1.xml']]);
    files['xl/charts/chart1.xml'] = chartXml(p, series);
    files['xl/styles.xml'] = STYLES;
    var sheets = [[CHART_SHEET, 'rId1', 'sheet1'], [SHEET, 'rId2', 'sheet2']];
    files['xl/workbook.xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView activeTab="0"/></bookViews><sheets>' +
      sheets.map(function (s, i) { return '<sheet name="' + esc(s[0]) + '" sheetId="' + (i + 1) + '" r:id="' + s[1] + '"/>'; }).join('') +
      '</sheets><calcPr calcId="191029"/></workbook>';
    var wr = sheets.map(function (s) { return [s[1], 'worksheet', 'worksheets/' + s[2] + '.xml']; });
    wr.push(['rId9', 'styles', 'styles.xml']);
    files['xl/_rels/workbook.xml.rels'] = rels(wr);
    files['_rels/.rels'] = rels([['rId1', 'officeDocument', 'xl/workbook.xml']]);
    files['[Content_Types].xml'] = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
      sheets.map(function (s) { return '<Override PartName="/xl/worksheets/' + s[2] + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'; }).join('') +
      '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
      '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' +
      '<Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>';
    return zip(files);
  }

  function rels(list) {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      list.map(function (r) { return '<Relationship Id="' + r[0] + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/' + r[1] + '" Target="' + r[2] + '"/>'; }).join('') +
      '</Relationships>';
  }

  // Formate: 0 Standard, 1 fett, 2 fett blau (Lauf-Titel), 3 fett mit drei Nachkommastellen
  var STYLES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<numFmts count="1"><numFmt numFmtId="164" formatCode="0.000"/></numFmts>' +
    '<fonts count="3"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="11"/><name val="Calibri"/><family val="2"/></font><font><b/><sz val="11"/><color rgb="FF1F5A9C"/><name val="Calibri"/><family val="2"/></font></fonts>' +
    '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/><xf numFmtId="164" fontId="1" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyFont="1"/></cellXfs>' +
    '<cellStyles count="1"><cellStyle name="Standard" xfId="0" builtinId="0"/></cellStyles></styleSheet>';

  // Diagramm auf dem Blatt „Diagramm“ ab B2, feste Größe 760 × 500 pt
  function drawingXml(col0) {
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
      '<xdr:oneCellAnchor><xdr:from><xdr:col>' + col0 + '</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
      '<xdr:ext cx="' + 760 * 12700 + '" cy="' + 500 * 12700 + '"/>' +
      '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Diagramm 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>' +
      '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
      '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/>' +
      '</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>';
  }

  function ln(color, w) { return '<a:ln w="' + w + '"><a:solidFill><a:srgbClr val="' + color + '"/></a:solidFill></a:ln>'; }
  function rich(text, sz, rot) {
    return '<c:tx><c:rich><a:bodyPr' + (rot ? ' rot="-5400000" vert="horz"' : '') + '/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="' + sz + '" b="1"/></a:pPr>' +
      '<a:r><a:rPr lang="de-DE" sz="' + sz + '" b="1"/><a:t>' + esc(text) + '</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/>';
  }
  function numRef(f, vals) {
    var pts = [];
    for (var i = 0; i < vals.length; i++) pts.push('<c:pt idx="' + i + '"><c:v>' + numStr(vals[i]) + '</c:v></c:pt>');
    return '<c:numRef><c:f>' + esc(f) + '</c:f><c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="' + vals.length + '"/>' + pts.join('') + '</c:numCache></c:numRef>';
  }
  function axisXml(ax, id, cross, pos, minor) {
    var o = '<c:valAx><c:axId val="' + id + '"/><c:scaling>' + (ax.log ? '<c:logBase val="10"/>' : '') +
      '<c:orientation val="minMax"/><c:max val="' + numStr(ax.max) + '"/><c:min val="' + numStr(ax.min) + '"/></c:scaling>' +
      '<c:delete val="0"/><c:axPos val="' + pos + '"/>' +
      '<c:majorGridlines><c:spPr>' + ln('D9D9D9', 9525) + '</c:spPr></c:majorGridlines>' +
      (minor ? '<c:minorGridlines><c:spPr>' + ln('F0F0F0', 9525) + '</c:spPr></c:minorGridlines>' : '') +
      (ax.label.length > 0 ? '<c:title>' + rich(ax.label, 1100, pos === 'l') + '</c:title>' : '') +
      '<c:numFmt formatCode="' + ax.numFormat() + '" sourceLinked="0"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/>' +
      '<c:spPr>' + ln('808080', 9525) + '</c:spPr>' +
      '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1000"/></a:pPr><a:endParaRPr lang="de-DE"/></a:p></c:txPr>' +
      '<c:crossAx val="' + cross + '"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/>';
    if (!ax.log) o += '<c:majorUnit val="' + numStr(ax.step) + '"/><c:minorUnit val="' + numStr(ax.step / ax.minorDiv()) + '"/>';
    return o + '</c:valAx>';
  }

  function chartXml(p, series) {
    var o = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'];
    o.push('<c:roundedCorners val="0"/><c:chart>');
    if (p.title.length > 0) o.push('<c:title>' + rich(p.title, 1500, false) + '</c:title><c:autoTitleDeleted val="0"/>');
    else o.push('<c:autoTitleDeleted val="1"/>');
    o.push('<c:plotArea><c:layout/><c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>');
    series.forEach(function (e, i) {
      var s = e.s, col = s.color.replace('#', '').toUpperCase();
      o.push('<c:ser><c:idx val="' + i + '"/><c:order val="' + i + '"/><c:tx><c:v>' + esc(s.name) + '</c:v></c:tx>');
      if (s.isLine) o.push('<c:spPr>' + ln(col, 28575) + '</c:spPr><c:marker><c:symbol val="none"/></c:marker>');
      else o.push('<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="' + p.markerSize + '"/>' +
        '<c:spPr><a:solidFill><a:srgbClr val="' + col + '"/></a:solidFill>' + ln(col, 9525) + '</c:spPr></c:marker>');
      o.push('<c:xVal>' + numRef(e.x, s.x) + '</c:xVal><c:yVal>' + numRef(e.y, s.y) + '</c:yVal><c:smooth val="0"/></c:ser>');
    });
    o.push('<c:axId val="500001"/><c:axId val="500002"/></c:scatterChart>');
    o.push(axisXml(p.X, 500001, 500002, 'b', p.minorGrid));
    o.push(axisXml(p.Y, 500002, 500001, 'l', p.minorGrid));
    o.push('</c:plotArea>');
    if (p.showLegend) o.push('<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>');
    o.push('<c:plotVisOnly val="0"/><c:dispBlanksAs val="gap"/></c:chart>');
    o.push('<c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>' + ln('D9D9D9', 9525) + '</c:spPr>');
    o.push('<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1000"/></a:pPr><a:endParaRPr lang="de-DE"/></a:p></c:txPr></c:chartSpace>');
    return o.join('');
  }

  // ---------- ZIP (ungepackt reicht, Excel liest das) ----------
  var CRC = (function () {
    var t = new Uint32Array(256);
    for (var n = 0; n < 256; n++) { var c = n; for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; }
    return t;
  })();
  function crc32(b) { var c = 0xFFFFFFFF; for (var i = 0; i < b.length; i++) c = CRC[(c ^ b[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }

  function zip(files) {
    var enc = new TextEncoder(), parts = [], central = [], offset = 0;
    Object.keys(files).forEach(function (name) {
      var data = enc.encode(files[name]), nm = enc.encode(name), crc = crc32(data);
      var h = new DataView(new ArrayBuffer(30));
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true);
      h.setUint16(8, 0, true); h.setUint16(10, 0, true); h.setUint16(12, 0x21, true);
      h.setUint32(14, crc, true); h.setUint32(18, data.length, true); h.setUint32(22, data.length, true);
      h.setUint16(26, nm.length, true); h.setUint16(28, 0, true);
      var cd = new DataView(new ArrayBuffer(46));
      cd.setUint32(0, 0x02014b50, true); cd.setUint16(4, 20, true); cd.setUint16(6, 20, true); cd.setUint16(8, 0x0800, true);
      cd.setUint16(10, 0, true); cd.setUint16(12, 0, true); cd.setUint16(14, 0x21, true);
      cd.setUint32(16, crc, true); cd.setUint32(20, data.length, true); cd.setUint32(24, data.length, true);
      cd.setUint16(28, nm.length, true); cd.setUint32(42, offset, true);
      parts.push(new Uint8Array(h.buffer), nm, data);
      central.push(new Uint8Array(cd.buffer), nm);
      offset += 30 + nm.length + data.length;
    });
    var cdSize = central.reduce(function (s, b) { return s + b.length; }, 0);
    var end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true);
    end.setUint16(8, Object.keys(files).length, true); end.setUint16(10, Object.keys(files).length, true);
    end.setUint32(12, cdSize, true); end.setUint32(16, offset, true);
    var all = parts.concat(central, [new Uint8Array(end.buffer)]);
    var out = new Uint8Array(offset + cdSize + 22), pos = 0;
    all.forEach(function (b) { out.set(b, pos); pos += b.length; });
    return out;
  }

  // Grenzen von Excel: 255 Reihen je Diagramm, 1.048.576 Zeilen, 16.384 Spalten
  function limits(ds, ny, pmax, tangent) {
    var series = ds.blocks.length * ny + (isNaN(pmax) ? 0 : 1) + (tangent ? 1 : 0);
    if (series > 255) return 'Zu viele Kurven für ein Excel-Diagramm (' + series + ', höchstens 255). Bitte weniger Größen auswählen.';
    if (ds.blocks.reduce(function (m, b) { return Math.max(m, b.rows.length); }, 0) + 2 > 1048576) return 'Die Datei hat mehr Messpunkte, als ein Excel-Blatt Zeilen hat.';
    if (ds.blocks.length * (ny + 2) + 8 + 3 * series > 16384) return 'Zu viele Simulationsläufe für die Spalten eines Excel-Blatts.';
    return null;
  }

  var api = {
    PREFIX: PREFIX, FACTOR: FACTOR, NONE: NONE, canPrefix: canPrefix, fmt: fmt, tryParse: tryParse, symbol: symbol,
    autoPrefix: autoPrefix, nice: nice, limits: limits, parse: parse, Axis: Axis, build: build, buildXlsx: buildXlsx, de: de
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api; else root.LTX = api;
})(this);
