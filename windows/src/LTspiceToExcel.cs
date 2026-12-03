// LTspice to Excel – wandelt den Textexport von LTspice in ein formatiertes Excel-Punktdiagramm um.
// Copyright (c) 2026 J4NN1KLA5 – Lizenz: AGPL-3.0
// Bewusst in C# 5 geschrieben: so baut es der csc.exe, der in jedem Windows mitgeliefert wird.
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;

[assembly: AssemblyTitle("LTspice to Excel")]
[assembly: AssemblyProduct("LTspice to Excel")]
[assembly: AssemblyCopyright("Copyright (c) 2026 J4NN1KLA5")]
[assembly: AssemblyVersion("1.0.0.0")]
[assembly: AssemblyFileVersion("1.0.0.0")]

namespace LtspiceToExcel
{
    // Ein Simulationslauf; bei .step-Analysen enthält die Datei mehrere davon
    class Block
    {
        public string Title = "";
        public List<double[]> Rows = new List<double[]>();
    }

    class Dataset
    {
        public string FilePath;
        public string Analysis;
        public List<string> Names = new List<string>();
        public List<string> Units = new List<string>();
        public List<Block> Blocks = new List<Block>();
        public int PointCount { get { return Blocks.Sum(b => b.Rows.Count); } }
    }

    static class Parser
    {
        static readonly Regex Num = new Regex(@"[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?");
        static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

        public static Dataset Load(string path)
        {
            string text = Decode(File.ReadAllBytes(path));
            List<string> lines = text.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries)
                                     .Where(l => l.Trim().Length > 0).ToList();
            if (lines.Count < 2) throw new FormatException("Die Datei enthält keine Messwerte.");

            string[] head = Split(lines[0]);
            if (head.Length < 2) throw new FormatException("Die Datei braucht mindestens zwei Spalten (z. B. Spannung und Strom).");

            var ds = new Dataset();
            ds.FilePath = path;
            string h0 = head[0].ToLowerInvariant();
            ds.Analysis = h0 == "time" ? "Transient-Analyse" : h0.StartsWith("freq") ? "AC-Analyse (Frequenzgang)" : "DC-Sweep";

            Block cur = null;
            bool[] complex = null;
            for (int i = 1; i < lines.Count; i++)
            {
                string l = lines[i].Trim();
                if (l.StartsWith("Step Information", StringComparison.OrdinalIgnoreCase))
                {
                    string t = l.Substring(l.IndexOf(':') + 1);
                    t = Regex.Replace(t, @"\s*\((Run|Step)[^)]*\)\s*$", "", RegexOptions.IgnoreCase);
                    cur = new Block { Title = Clean(Units.StepTitle(t.Trim())) };
                    ds.Blocks.Add(cur);
                    continue;
                }
                if (cur == null) { cur = new Block(); ds.Blocks.Add(cur); }

                string[] f = Split(l);
                if (f.Length != head.Length)
                    throw new FormatException(string.Format("Zeile {0} hat {1} statt {2} Werte:\n{3}", i + 1, f.Length, head.Length, l));

                if (complex == null)
                {
                    // AC-Analysen liefern komplexe Werte: "(-3dB,-45°)" oder "Re,Im" -> Betrag in dB und Phase in °
                    complex = f.Select(v => v.StartsWith("(") || (v.Contains(",") && !DecComma.IsMatch(v))).ToArray();
                    for (int j = 0; j < head.Length; j++)
                    {
                        if (complex[j])
                        {
                            ds.Names.Add(Clean("Betrag " + head[j])); ds.Units.Add("dB");
                            ds.Names.Add(Clean("Phase " + head[j])); ds.Units.Add("°");
                        }
                        else { ds.Names.Add(Clean(head[j])); ds.Units.Add(Units.Guess(head[j], j)); }
                    }
                }

                var row = new List<double>(ds.Names.Count);
                for (int j = 0; j < f.Length; j++)
                {
                    MatchCollection m = Num.Matches(f[j]);
                    if (complex[j])
                    {
                        if (m.Count < 2) throw new FormatException(string.Format("Zeile {0}: '{1}' ist kein komplexer Wert.", i + 1, f[j]));
                        double a, b;
                        if (!double.TryParse(m[0].Value, NumberStyles.Float, Inv, out a) || !double.TryParse(m[1].Value, NumberStyles.Float, Inv, out b))
                            throw new FormatException(string.Format("Zeile {0}: '{1}' ist kein gültiger Wert.", i + 1, f[j]));
                        if (double.IsInfinity(a) || double.IsInfinity(b)) throw new FormatException(string.Format("Zeile {0}: '{1}' ist kein gültiger Wert.", i + 1, f[j]));
                        if (f[j].IndexOf("dB", StringComparison.OrdinalIgnoreCase) >= 0) { row.Add(a); row.Add(b); }
                        else { row.Add(20 * Math.Log10(Math.Sqrt(a * a + b * b))); row.Add(Math.Atan2(b, a) * 180 / Math.PI); }
                    }
                    else
                    {
                        double v;
                        string sv = DecComma.IsMatch(f[j]) ? f[j].Replace(',', '.') : f[j];   // z. B. aus Excel mit Dezimalkomma gespeichert
                        if (!double.TryParse(sv, NumberStyles.Float, Inv, out v) || double.IsNaN(v) || double.IsInfinity(v))
                            throw new FormatException(string.Format("Zeile {0}: '{1}' ist keine Zahl.", i + 1, f[j]));
                        row.Add(v);
                    }
                }
                cur.Rows.Add(row.ToArray());
            }
            ds.Blocks.RemoveAll(b => b.Rows.Count == 0);
            if (ds.Blocks.Count == 0) throw new FormatException("Die Datei enthält keine Messwerte.");
            return ds;
        }

        // eine Zahl mit Dezimalkomma ("0,5"); LTspice-Komplexwerte haben dagegen immer Punkt und Exponent
        static readonly Regex DecComma = new Regex(@"^[-+]?\d*,\d+([eE][-+]?\d+)?$");

        // Namen aus der Datei: Steuerzeichen raus, Länge begrenzen (Excel-Zellen und Legenden)
        static string Clean(string s)
        {
            s = Regex.Replace(s ?? "", @"[\u0000-\u001F\u007F]", " ").Trim();
            return s.Length > 120 ? s.Substring(0, 120) + "…" : s;
        }

        static string[] Split(string line)
        {
            line = line.Trim();
            if (line.Contains('\t')) return line.Split('\t').Select(s => s.Trim()).Where(s => s.Length > 0).ToArray();
            return Regex.Split(line, @"\s+");
        }

        // LTspice schreibt je nach Version ANSI, UTF-8 oder UTF-16
        static string Decode(byte[] b)
        {
            if (b.Length >= 2 && b[0] == 0xFF && b[1] == 0xFE) return Encoding.Unicode.GetString(b, 2, b.Length - 2);
            if (b.Length >= 2 && b[0] == 0xFE && b[1] == 0xFF) return Encoding.BigEndianUnicode.GetString(b, 2, b.Length - 2);
            if (b.Length >= 3 && b[0] == 0xEF && b[1] == 0xBB && b[2] == 0xBF) return Encoding.UTF8.GetString(b, 3, b.Length - 3);
            if (b.Length >= 4 && b[1] == 0 && b[3] == 0) return Encoding.Unicode.GetString(b);
            try { return new UTF8Encoding(false, true).GetString(b); }
            catch (DecoderFallbackException) { return Encoding.GetEncoding(1252).GetString(b); }
        }
    }

    static class Units
    {
        public static readonly string[] Prefix = { "G", "M", "k", "", "m", "µ", "n", "p" };
        public static readonly double[] Factor = { 1e9, 1e6, 1e3, 1, 1e-3, 1e-6, 1e-9, 1e-12 };
        public const int None = 3;
        static readonly string[] Scalable = { "V", "A", "s", "Hz", "W", "Ω" };
        public static readonly CultureInfo De = new CultureInfo("de-DE");

        public static bool CanPrefix(string unit) { return Array.IndexOf(Scalable, unit) >= 0; }

        public static string Guess(string name, int idx)
        {
            string n = name.Trim(), l = n.ToLowerInvariant();
            if (idx == 0)
            {
                if (l == "time") return "s";
                if (l.StartsWith("freq")) return "Hz";
                if (l == "temp" || l == "temperature") return "°C";
            }
            if (Regex.IsMatch(n, @"^I[a-z]*\(", RegexOptions.IgnoreCase)) return "A";
            if (Regex.IsMatch(n, @"^V[a-z]*\(", RegexOptions.IgnoreCase)) return "V";
            // erste Spalte beim DC-Sweep ist der Name der Quelle, z. B. V1 oder I1
            if (idx == 0 && Regex.IsMatch(n, @"^V\w*$", RegexOptions.IgnoreCase)) return "V";
            if (idx == 0 && Regex.IsMatch(n, @"^I\w*$", RegexOptions.IgnoreCase)) return "A";
            return "";
        }

        // Formelzeichen für die Achsenbeschriftung, z. B. V(n001) -> U(n001)
        public static string Symbol(string name, string unit)
        {
            string n = name.Trim();
            if (unit == "s" && n.ToLowerInvariant() == "time") return "t";
            if (unit == "Hz") return "f";
            if (unit == "°C") return "ϑ";
            if (unit == "V")
            {
                if (n.StartsWith("V(", StringComparison.OrdinalIgnoreCase)) return "U" + n.Substring(1);
                if (!n.Contains("(")) return "U(" + n + ")";
            }
            if (unit == "A" && !n.Contains("(")) return "I(" + n + ")";
            return n;
        }

        // "I1=25µ" -> "I1 = 25 µA" (Einheit aus dem Anfangsbuchstaben des Parameters)
        public static string StepTitle(string t)
        {
            Match m = Regex.Match(t, @"^(\w+)\s*=\s*([-+]?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?)\s*(meg|[fpnuµmkg])?$", RegexOptions.IgnoreCase);
            if (!m.Success) return t;
            string name = m.Groups[1].Value, pre = m.Groups[3].Value;
            string lp = pre.ToLowerInvariant();
            string p = lp == "meg" ? "M" : lp == "u" || lp == "µ" ? "µ" : lp == "g" ? "G" : lp;
            char c0 = char.ToUpperInvariant(name[0]);
            string unit = c0 == 'I' ? "A" : c0 == 'V' ? "V" : c0 == 'R' ? "Ω" : c0 == 'C' ? "F" : c0 == 'L' ? "H" : "";
            string num = double.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture).ToString("G6", De);
            return name + " = " + num + (p.Length + unit.Length > 0 ? " " + p + unit : "");
        }

        public static int AutoPrefix(string unit, double maxAbs)
        {
            if (!CanPrefix(unit) || !(maxAbs > 0)) return None;
            int best = Factor.Length - 1;
            for (int i = 0; i < Factor.Length; i++) if (maxAbs / Factor[i] >= 1 - 1e-9) { best = i; break; }
            if (unit == "s" && best < None) best = None;
            if (unit != "Hz" && best < 2) best = 2;
            return best;
        }

        public static string Fmt(double v)
        {
            if (Math.Abs(v) < 1e-300) return "0";
            return Math.Round(v, 9).ToString("0.#########", De);
        }

        public static bool TryParse(string s, out double v)
        {
            s = (s ?? "").Trim().Replace(" ", "").Replace(',', '.');
            return double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out v) && !double.IsNaN(v) && !double.IsInfinity(v);
        }
    }

    class AxisCfg
    {
        public string Unit = "";
        public int Prefix = Units.None;
        public string Label = "";
        public double Min, Max, Step;
        public bool Log;

        public double Factor { get { return Units.CanPrefix(Unit) ? Units.Factor[Prefix] : 1; } }
        public string UnitText { get { return Units.CanPrefix(Unit) ? Units.Prefix[Prefix] + Unit : Unit; } }

        // Faktor für eine Spalte: nur Größen mit derselben Art Einheit werden mit dem Präfix skaliert
        public double FactorFor(string colUnit) { return Units.CanPrefix(colUnit) && Units.CanPrefix(Unit) ? Factor : 1; }
        public string UnitFor(string colUnit) { return Units.CanPrefix(colUnit) && Units.CanPrefix(Unit) ? Units.Prefix[Prefix] + colUnit : colUnit; }

        // Zahlenformat der Achsenbeschriftung (Excel-Code, gilt in .NET genauso)
        public string NumFormat()
        {
            if (Log) return "General";
            for (int d = 0; d <= 9; d++)
            {
                double m = Math.Pow(10, d);
                if (IsInt(Step * m) && IsInt(Min * m)) return d == 0 ? "0" : "0." + new string('0', d);
            }
            return "0.00";
        }
        static bool IsInt(double v) { return Math.Abs(v - Math.Round(v)) < 1e-6 * Math.Max(1, Math.Abs(v)); }

        public int MinorDiv()
        {
            double mant = Step / Math.Pow(10, Math.Floor(Math.Log10(Step)));
            return Math.Abs(mant - 2) < 1e-6 ? 4 : 5;
        }

        public double Tr(double v) { return Log ? (v > 0 ? Math.Log10(v) : double.NaN) : v; }
        public double Norm(double v) { return (Tr(v) - Tr(Min)) / (Tr(Max) - Tr(Min)); }

        public List<double> MajorTicks()
        {
            var t = new List<double>();
            if (Log)
            {
                for (int k = (int)Math.Floor(Math.Log10(Min) + 1e-9); k <= (int)Math.Ceiling(Math.Log10(Max) - 1e-9); k++)
                {
                    double v = Math.Pow(10, k);
                    if (v >= Min * (1 - 1e-9) && v <= Max * (1 + 1e-9)) t.Add(v);
                }
                return t;
            }
            for (int i = 0; i <= 500; i++)
            {
                double v = Min + i * Step;
                if (v > Max + Step * 1e-6) break;
                t.Add(Math.Abs(v) < Step * 1e-9 ? 0 : v);
            }
            return t;
        }

        public List<double> MinorTicks()
        {
            var t = new List<double>();
            if (Log)
            {
                for (int k = (int)Math.Floor(Math.Log10(Min)); k <= (int)Math.Ceiling(Math.Log10(Max)); k++)
                    for (int m = 2; m <= 9; m++)
                    {
                        double v = m * Math.Pow(10, k);
                        if (v > Min && v < Max) t.Add(v);
                    }
                return t;
            }
            double s = Step / MinorDiv();
            for (int i = 0; i <= 2500; i++)
            {
                double v = Min + i * s;
                if (v > Max + s * 1e-6) break;
                t.Add(v);
            }
            return t;
        }

        public string Label4(double v)
        {
            return Log ? v.ToString("0.##########", Units.De) : v.ToString(NumFormat(), Units.De);
        }
    }

    class Series
    {
        public string Name;
        public double[] X, Y;
        public Color Color;
        public bool IsLine;
    }

    class Plan
    {
        public Dataset Ds;
        public int XCol;
        public List<int> YCols = new List<int>();
        public AxisCfg X, Y;
        public string Title = "";
        public int MarkerSize = 3;
        public bool Legend, MinorGrid, Tangent;
        public double Pmax = double.NaN;
        public double Thin;          // Mindestabstand der Diagrammpunkte (Anteil der Diagrammhöhe), 0 = alle Punkte
        public bool Thinned;

        public List<Series> Data = new List<Series>();
        public Series Hyperbel, TangentLine;
        public double Us = double.NaN;
        public int TanFrom = -1, TanTo = -1;   // Datenpunkte (Index) der Tangenten-Ausgleichsgerade
        public string Info = "";

        public static readonly Color[] Palette = {
            C("#2F6FEB"), C("#F28C28"), C("#1E9E62"), C("#D64545"), C("#8B5CF6"),
            C("#0EA5A8"), C("#DB2777"), C("#6B7280"), C("#B45309"), C("#4338CA") };
        public static Color C(string hex) { return (Color)ColorConverter.ConvertFromString(hex); }

        public IEnumerable<Series> All()
        {
            foreach (Series s in Data) yield return s;
            if (Hyperbel != null) yield return Hyperbel;
            if (TangentLine != null) yield return TangentLine;
        }
        public bool ShowLegend { get { return Legend && All().Count() > 1; } }

        public void Build()
        {
            bool multi = Ds.Blocks.Count > 1;
            int k = 0;
            double fx = X.FactorFor(Ds.Units[XCol]);
            for (int b = 0; b < Ds.Blocks.Count; b++)
                foreach (int yc in YCols)
                {
                    Block bl = Ds.Blocks[b];
                    double fy = Y.FactorFor(Ds.Units[yc]);
                    var s = new Series { X = new double[bl.Rows.Count], Y = new double[bl.Rows.Count] };
                    for (int i = 0; i < bl.Rows.Count; i++) { s.X[i] = bl.Rows[i][XCol] / fx; s.Y[i] = bl.Rows[i][yc] / fy; }
                    var parts = new List<string>();
                    if (multi) parts.Add(bl.Title);
                    if (YCols.Count > 1 || !multi) parts.Add(Ds.Names[yc]);
                    s.Name = string.Join(" · ", parts);
                    s.Color = Palette[k++ % Palette.Length];
                    Data.Add(s);
                }

            bool single = !multi && YCols.Count == 1;
            if (!double.IsNaN(Pmax))
            {
                if (!single || Ds.Units[XCol] != "V" || Ds.Units[YCols[0]] != "A")
                    Info += "Leistungshyperbel geht nur bei einer einzelnen Kennlinie I über U. ";
                else
                {
                    Series d = Data[0];
                    var xs = new List<double>(); var ys = new List<double>();
                    for (int i = 0; i < d.X.Length; i++)
                        if (d.X[i] > 0) { xs.Add(d.X[i]); ys.Add(Pmax / (d.X[i] * X.Factor) / Y.FactorFor("A")); }
                    if (xs.Count == 0) { Info += "Für die Leistungshyperbel fehlen positive Spannungswerte. "; goto tangent; }
                    Hyperbel = new Series { X = xs.ToArray(), Y = ys.ToArray(), Color = C("#F28C28"),
                        Name = "Leistungshyperbel (Pmax = " + Units.Fmt(Pmax) + " W)" };
                    if (Data[0].Color == Hyperbel.Color) Hyperbel.Color = C("#E0712C");
                }
            }

        tangent:
            if (Tangent)
            {
                // nur bei einer Diodenkennlinie sinnvoll; bei z. B. einem Sinus wäre die Ausgleichsgerade waagerecht (U_S unsinnig, #DIV/0! in Excel)
                if (!single || Ds.Units[XCol] != "V" || Ds.Units[YCols[0]] != "A") Info += "Die Tangente geht nur bei einer einzelnen Kennlinie I über U. ";
                else
                {
                    Series d = Data[0];
                    int n = d.X.Length;
                    // wie von Hand: Gerade an den oberen Teil der im Diagramm sichtbaren Kennlinie legen
                    Func<int, bool> visible = i => d.X[i] > 0 && d.X[i] >= X.Min && d.X[i] <= X.Max && d.Y[i] >= Y.Min && d.Y[i] <= Y.Max;
                    double ymax = double.MinValue;
                    for (int i = 0; i < n; i++) if (visible(i) && d.Y[i] > ymax) ymax = d.Y[i];
                    int a = -1, e = -1;
                    for (int i = 0; i < n; i++)
                        if (visible(i) && d.Y[i] >= 0.5 * ymax) { if (a < 0) a = i; e = i; }
                        else if (a >= 0) break;
                    if (a < 0 || e - a < 1 || !(ymax > 0)) Info += "Für die Tangente gibt es zu wenige Punkte im steilen Bereich. ";
                    else
                    {
                        double sx = 0, sy = 0, sxx = 0, sxy = 0; int m = e - a + 1;
                        for (int i = a; i <= e; i++) { sx += d.X[i]; sy += d.Y[i]; sxx += d.X[i] * d.X[i]; sxy += d.X[i] * d.Y[i]; }
                        double slope = (m * sxy - sx * sy) / (m * sxx - sx * sx);
                        double icpt = (sy - slope * sx) / m;
                        if (!(slope > 0)) Info += "Die Kennlinie steigt nicht an – keine Tangente möglich. ";
                        else
                        {
                            Us = -icpt / slope;
                            TanFrom = a; TanTo = e;
                            double xe = Math.Min(X.Max, (Y.Max - icpt) / slope);   // Linie bis zum oberen Diagrammrand
                            TangentLine = new Series { X = new[] { Us, xe }, Y = new[] { 0.0, slope * xe + icpt },
                                Color = C("#D62828"), IsLine = true, Name = "Tangente" };
                            Info += "Schleusenspannung U_S ≈ " + Us.ToString("0.000", Units.De) + " " + X.UnitText
                                  + " (Tangente an " + d.Y[a].ToString("G3", Units.De) + " bis " + d.Y[e].ToString("G3", Units.De) + " " + Y.UnitText
                                  + "; kleinerer Strombereich auf der Y-Achse ergibt eine kleinere U_S). ";
                        }
                    }
                }
            }

            // erst nach Tangente/Hyperbel ausdünnen, die rechnen mit allen Messwerten
            if (Thin > 0)
            {
                for (int i = 0; i < Data.Count; i++) Data[i] = ThinOut(Data[i]);
                if (Hyperbel != null) Hyperbel = ThinOut(Hyperbel);
                Thinned = true;
            }
        }

        // Punkte so auswählen, dass sie im Diagramm gleichmäßig verteilt liegen, auch im steilen Teil der Kennlinie
        Series ThinOut(Series s)
        {
            var xs = new List<double>(); var ys = new List<double>();
            double lu = 0, lv = 0;
            int n = s.X.Length;
            for (int i = 0; i < n; i++)
            {
                double u = X.Norm(s.X[i]) * 1.5, v = Y.Norm(s.Y[i]);   // Diagramm ist ca. 1,5-mal so breit wie hoch
                if (double.IsNaN(u) || double.IsNaN(v)) continue;
                if (xs.Count == 0 || i == n - 1 || (u - lu) * (u - lu) + (v - lv) * (v - lv) >= Thin * Thin)
                {
                    xs.Add(s.X[i]); ys.Add(s.Y[i]); lu = u; lv = v;
                }
            }
            return new Series { Name = s.Name, Color = s.Color, IsLine = s.IsLine, X = xs.ToArray(), Y = ys.ToArray() };
        }
    }

    // Vorschau des Diagramms, so nah wie möglich am späteren Excel-Diagramm
    class PlotView : FrameworkElement
    {
        public Plan Plan;
        static readonly Typeface Tf = new Typeface(new FontFamily("Segoe UI"), FontStyles.Normal, FontWeights.Normal, FontStretches.Normal);
        static readonly Typeface TfB = new Typeface(new FontFamily("Segoe UI"), FontStyles.Normal, FontWeights.SemiBold, FontStretches.Normal);
        static readonly Brush Dark = Frozen("#1F2937"), Mid = Frozen("#4B5563");
        static readonly Pen Grid = FrozenPen("#DCDFE4", 1), Minor = FrozenPen("#EEF0F3", 1), AxisPen = FrozenPen("#6B7280", 1.2);

        static Brush Frozen(string c) { var b = new SolidColorBrush(Plan.C(c)); b.Freeze(); return b; }
        static Pen FrozenPen(string c, double w) { var p = new Pen(Frozen(c), w); p.Freeze(); return p; }

        FormattedText Ft(string s, Typeface tf, double size, Brush b, double ppd)
        {
            return new FormattedText(s, Units.De, FlowDirection.LeftToRight, tf, size, b, ppd);
        }

        protected override void OnRender(DrawingContext dc)
        {
            double W = ActualWidth, H = ActualHeight;
            dc.DrawRectangle(Brushes.White, null, new Rect(0, 0, W, H));
            Plan p = Plan;
            if (p == null || W < 220 || H < 180) return;
            double ppd = VisualTreeHelper.GetDpi(this).PixelsPerDip;

            double top = 14;
            if (p.Title.Length > 0)
            {
                FormattedText t = Ft(p.Title, TfB, 17, Dark, ppd);
                t.MaxTextWidth = W - 40; t.Trimming = TextTrimming.CharacterEllipsis; t.MaxLineCount = 1;
                dc.DrawText(t, new Point(Math.Max(20, (W - t.Width) / 2), top));
                top += t.Height + 14;
            }
            else top += 10;

            // Legende unten, mehrzeilig
            var legend = p.ShowLegend ? p.All().ToList() : new List<Series>();
            var legendRows = new List<List<Tuple<Series, FormattedText>>>();
            var rowCur = new List<Tuple<Series, FormattedText>>();
            double rowW = 0, maxRowW = W - 60;
            foreach (Series s in legend)
            {
                FormattedText ft = Ft(s.Name, Tf, 12, Mid, ppd);
                double iw = 22 + ft.Width + 18;
                if (rowCur.Count > 0 && rowW + iw > maxRowW) { legendRows.Add(rowCur); rowCur = new List<Tuple<Series, FormattedText>>(); rowW = 0; }
                rowCur.Add(Tuple.Create(s, ft)); rowW += iw;
            }
            if (rowCur.Count > 0) legendRows.Add(rowCur);
            double legendH = legendRows.Count > 0 ? legendRows.Count * 20 + 10 : 0;

            List<double> xt = p.X.MajorTicks(), yt = p.Y.MajorTicks();
            double yLabW = 0;
            foreach (double v in yt) yLabW = Math.Max(yLabW, Ft(p.Y.Label4(v), Tf, 12, Mid, ppd).Width);
            bool hasXT = p.X.Label.Length > 0, hasYT = p.Y.Label.Length > 0;
            double L = 16 + (hasYT ? 24 : 0) + yLabW + 8, R = 28;
            double B = 10 + 18 + (hasXT ? 26 : 0) + legendH;
            var pa = new Rect(L, top, Math.Max(20, W - L - R), Math.Max(20, H - top - B));

            double x0 = p.X.Tr(p.X.Min), x1 = p.X.Tr(p.X.Max), y0 = p.Y.Tr(p.Y.Min), y1 = p.Y.Tr(p.Y.Max);
            Func<double, double> MX = v => pa.Left + (p.X.Tr(v) - x0) / (x1 - x0) * pa.Width;
            Func<double, double> MY = v => pa.Bottom - (p.Y.Tr(v) - y0) / (y1 - y0) * pa.Height;

            if (p.MinorGrid)
            {
                foreach (double v in p.X.MinorTicks()) dc.DrawLine(Minor, new Point(MX(v), pa.Top), new Point(MX(v), pa.Bottom));
                foreach (double v in p.Y.MinorTicks()) dc.DrawLine(Minor, new Point(pa.Left, MY(v)), new Point(pa.Right, MY(v)));
            }
            foreach (double v in xt)
            {
                double x = MX(v);
                dc.DrawLine(Grid, new Point(x, pa.Top), new Point(x, pa.Bottom));
                FormattedText ft = Ft(p.X.Label4(v), Tf, 12, Mid, ppd);
                dc.DrawText(ft, new Point(x - ft.Width / 2, pa.Bottom + 6));
            }
            foreach (double v in yt)
            {
                double y = MY(v);
                dc.DrawLine(Grid, new Point(pa.Left, y), new Point(pa.Right, y));
                FormattedText ft = Ft(p.Y.Label4(v), Tf, 12, Mid, ppd);
                dc.DrawText(ft, new Point(pa.Left - 8 - ft.Width, y - ft.Height / 2));
            }

            // Achsen schneiden sich wie in Excel bei 0, sonst am Rand
            double ax = (!p.X.Log && p.X.Min < 0 && p.X.Max > 0) ? 0 : p.X.Min;
            double ay = (!p.Y.Log && p.Y.Min < 0 && p.Y.Max > 0) ? 0 : p.Y.Min;
            dc.DrawLine(AxisPen, new Point(MX(ax), pa.Top), new Point(MX(ax), pa.Bottom));
            dc.DrawLine(AxisPen, new Point(pa.Left, MY(ay)), new Point(pa.Right, MY(ay)));

            if (hasXT)
            {
                FormattedText ft = Ft(p.X.Label, TfB, 13, Dark, ppd);
                dc.DrawText(ft, new Point(pa.Left + (pa.Width - ft.Width) / 2, pa.Bottom + 28));
            }
            if (hasYT)
            {
                FormattedText ft = Ft(p.Y.Label, TfB, 13, Dark, ppd);
                double cx = 14 + ft.Height / 2, cy = pa.Top + pa.Height / 2;
                dc.PushTransform(new RotateTransform(-90, cx, cy));
                dc.DrawText(ft, new Point(cx - ft.Width / 2, cy - ft.Height / 2));
                dc.Pop();
            }

            double r = Math.Max(1.1, p.MarkerSize * 0.62);
            dc.PushClip(new RectangleGeometry(new Rect(pa.Left - r, pa.Top - r, pa.Width + 2 * r, pa.Height + 2 * r)));
            foreach (Series s in p.All())
            {
                var br = new SolidColorBrush(s.Color); br.Freeze();
                if (s.IsLine)
                {
                    var pen = new Pen(br, 2.2); pen.Freeze();
                    dc.DrawLine(pen, new Point(MX(s.X[0]), MY(s.Y[0])), new Point(MX(s.X[1]), MY(s.Y[1])));
                    continue;
                }
                int stride = Math.Max(1, s.X.Length / 6000);
                for (int i = 0; i < s.X.Length; i += stride)
                {
                    double x = MX(s.X[i]), y = MY(s.Y[i]);
                    if (double.IsNaN(x) || double.IsNaN(y) || x < pa.Left - r || x > pa.Right + r || y < pa.Top - r || y > pa.Bottom + r) continue;
                    dc.DrawEllipse(br, null, new Point(x, y), r, r);
                }
            }
            dc.Pop();

            double ly = H - legendH + 4;
            foreach (var row in legendRows)
            {
                double w = row.Sum(t => 22 + t.Item2.Width + 18) - 18;
                double lx = (W - w) / 2;
                foreach (var t in row)
                {
                    var br = new SolidColorBrush(t.Item1.Color); br.Freeze();
                    if (t.Item1.IsLine) dc.DrawLine(new Pen(br, 2.2), new Point(lx, ly + 9), new Point(lx + 16, ly + 9));
                    else dc.DrawEllipse(br, null, new Point(lx + 8, ly + 9), 4, 4);
                    dc.DrawText(t.Item2, new Point(lx + 22, ly + 9 - t.Item2.Height / 2));
                    lx += 22 + t.Item2.Width + 18;
                }
                ly += 20;
            }
        }
    }

    static class ExcelExport
    {
        // Blatt 1 nur Diagramm, Blatt 2 alle Daten. Beide Blätter zusammen in eine andere Datei kopiert, nehmen die Bezüge mit.
        const string SheetName = "Daten", ChartSheetName = "Diagramm";
        static readonly CultureInfo Inv = CultureInfo.InvariantCulture;

        static string Col(int c)
        {
            string s = "";
            while (c > 0) { int m = (c - 1) % 26; s = (char)('A' + m) + s; c = (c - 1) / 26; }
            return s;
        }
        static string A(int r, int c) { return Col(c) + r; }
        static string Abs(int r, int c) { return "$" + Col(c) + "$" + r; }
        static string Rg(int r1, int c1, int r2, int c2) { return A(r1, c1) + ":" + A(r2, c2); }
        static string Head(string name, string unit) { return Txt(unit.Length > 0 ? name + " in " + unit : name); }
        // Texte aus der Datei nie als Formel ausführen lassen: führendes = + - @ wird mit Apostroph als Text markiert
        static string Txt(string s) { return s.Length > 0 && "=+-@\t\r".IndexOf(s[0]) >= 0 ? "'" + s : s; }
        static int Rgb(Color c) { return c.R | (c.G << 8) | (c.B << 16); }

        public static void Run(Plan p, string target)
        {
            Type t = Type.GetTypeFromProgID("Excel.Application");
            if (t == null) throw new InvalidOperationException("Microsoft Excel wurde auf diesem PC nicht gefunden.");
            dynamic xl = Activator.CreateInstance(t);
            try
            {
                xl.DisplayAlerts = false;
                xl.ScreenUpdating = false;
                dynamic wb = xl.Workbooks.Add();
                while (wb.Worksheets.Count > 1) wb.Worksheets[2].Delete();
                dynamic ws = wb.Worksheets[1];
                ws.Name = SheetName;
                // Zahlenformate immer in Excels Landesschreibweise setzen (über COM sonst je nach Sprache falsch gedeutet)
                string dec = xl.International[3];
                string gen = ws.Range["A1"].NumberFormatLocal;

                Dataset ds = p.Ds;
                bool multi = ds.Blocks.Count > 1;
                int head = multi ? 2 : 1, ny = p.YCols.Count, width = 1 + ny;
                double fx = p.X.FactorFor(ds.Units[p.XCol]);
                var sx = new string[p.Data.Count];
                var sy = new string[p.Data.Count];
                double[] x0 = ds.Blocks[0].Rows.Select(r => r[p.XCol] / fx).ToArray();

                // Messwerte: je Simulationslauf ein Spaltenblock (x, y1, y2 ...)
                int col = 1;
                for (int b = 0; b < ds.Blocks.Count; b++)
                {
                    Block bl = ds.Blocks[b];
                    int n = bl.Rows.Count;
                    var arr = new object[n + 1, width];
                    arr[0, 0] = Head(ds.Names[p.XCol], p.X.UnitFor(ds.Units[p.XCol]));
                    for (int j = 0; j < ny; j++) arr[0, j + 1] = Head(ds.Names[p.YCols[j]], p.Y.UnitFor(ds.Units[p.YCols[j]]));
                    for (int i = 0; i < n; i++)
                    {
                        arr[i + 1, 0] = bl.Rows[i][p.XCol] / fx;
                        for (int j = 0; j < ny; j++) arr[i + 1, j + 1] = bl.Rows[i][p.YCols[j]] / p.Y.FactorFor(ds.Units[p.YCols[j]]);
                    }
                    if (multi)
                    {
                        dynamic tc = ws.Range[A(1, col)];
                        tc.Value2 = Txt(bl.Title);
                        tc.Font.Bold = true;
                        tc.Font.Color = 0x9C5A1F;
                    }
                    ws.Range[Rg(head, col, head + n, col + width - 1)].Value2 = arr;
                    ws.Range[Rg(head, col, head, col + width - 1)].Font.Bold = true;
                    for (int j = 0; j < ny; j++)
                    {
                        sx[b * ny + j] = Rg(head + 1, col, head + n, col);
                        sy[b * ny + j] = Rg(head + 1, col + 1 + j, head + n, col + 1 + j);
                    }
                    col += width + 1;
                }
                int lastCol = col - 2;
                int nRows = ds.Blocks[0].Rows.Count, lastRow = head + nRows;

                // Auswertung: Imax = Pmax / U mit absolutem Bezug auf die Pmax-Zelle
                int extra = width + 1;
                string hx = null, hy = null, pmaxRef = null, fxs = "", fys = "";
                if (p.Hyperbel != null)
                {
                    int c = extra;
                    ws.Range[A(1, c)].Value2 = Head("Imax", p.Y.UnitFor("A"));
                    ws.Range[A(1, c + 1)].Value2 = "Pmax=Ptot in W";
                    ws.Range[A(1, c + 2)].Value2 = p.Pmax;
                    ws.Range[Rg(1, c, 1, c + 2)].Font.Bold = true;
                    int r0 = -1;
                    for (int i = 0; i < x0.Length; i++) if (x0[i] > 0) { r0 = head + 1 + i; break; }
                    fxs = p.X.Factor == 1 ? "" : "*" + p.X.Factor.ToString("R", Inv);
                    fys = p.Y.FactorFor("A") == 1 ? "" : "/" + p.Y.FactorFor("A").ToString("R", Inv);
                    pmaxRef = Abs(1, c + 2);
                    ws.Range[Rg(r0, c, lastRow, c)].Formula = "=" + Abs(1, c + 2) + "/(" + A(r0, 1) + fxs + ")" + fys;
                    // nur Zeilen mit U > 0 behalten die Formel (sonst #DIV/0! bzw. negative Werte bei rückwärts laufenden Sweeps)
                    for (int i = r0 - head - 1; i < x0.Length; i++) if (x0[i] <= 0) ws.Cells[head + 1 + i, c].ClearContents();
                    hx = Rg(r0, 1, lastRow, 1);
                    hy = Rg(r0, c, lastRow, c);
                    lastCol = Math.Max(lastCol, c + 2);
                    extra = c + 4;
                }

                // Auswertung: Schleusenspannung aus Ausgleichsgerade, Rechnung in Excel nachvollziehbar
                string tx = null, ty = null;
                if (p.TangentLine != null)
                {
                    int c = extra;
                    int a = head + 1 + p.TanFrom;
                    int b2 = head + 1 + p.TanTo;
                    string ry = Rg(a, 2, b2, 2), rx = Rg(a, 1, b2, 1);
                    ws.Range[A(1, c)].Value2 = Head("U_S (Schleusenspannung)", p.X.UnitText);
                    ws.Range[A(1, c + 1)].Formula = "=-INTERCEPT(" + ry + "," + rx + ")/SLOPE(" + ry + "," + rx + ")";
                    ws.Range[A(1, c + 1)].NumberFormatLocal = "0" + dec + "000";
                    ws.Range[A(2, c)].Value2 = "Tangente aus Zeilen";
                    ws.Range[A(2, c + 1)].Value2 = a + " bis " + b2;
                    ws.Range[A(4, c)].Value2 = "Tangente x";
                    ws.Range[A(4, c + 1)].Value2 = "Tangente y";
                    ws.Range[Rg(5, c, 6, c + 1)].Value2 = new object[,] {
                        { p.TangentLine.X[0], p.TangentLine.Y[0] }, { p.TangentLine.X[1], p.TangentLine.Y[1] } };
                    ws.Range[Rg(1, c, 4, c + 1)].Font.Bold = true;
                    tx = Rg(5, c, 6, c);
                    ty = Rg(5, c + 1, 6, c + 1);
                    lastCol = Math.Max(lastCol, c + 1);
                }

                ws.Range[Rg(1, 1, 1, lastCol)].EntireColumn.ColumnWidth = multi ? 13 : 16;

                // Datenquellen der Diagrammreihen; ausgedünnte Punkte stehen auf demselben Blatt rechts neben allen Messwerten
                var series = new List<Tuple<Series, object, object>>();
                if (p.Thinned)
                {
                    int tc = lastCol + 2;
                    ws.Range[A(1, tc)].Value2 = "Gleichmäßig ausgedünnte Punkte für das Diagramm (alle Messwerte stehen links).";
                    var plotted = new List<Series>(p.Data);
                    if (p.Hyperbel != null) plotted.Add(p.Hyperbel);
                    int c = tc;
                    foreach (Series s in plotted)
                    {
                        int n = s.X.Length;
                        var arr = new object[n + 1, 2];
                        arr[0, 0] = Head("x", p.X.UnitText);
                        arr[0, 1] = Head("y", p.Y.UnitText);
                        for (int i = 0; i < n; i++) { arr[i + 1, 0] = s.X[i]; arr[i + 1, 1] = s.Y[i]; }
                        ws.Range[A(3, c)].Value2 = Txt(s.Name);
                        ws.Range[Rg(3, c, 4, c + 1)].Font.Bold = true;
                        ws.Range[Rg(4, c, 4 + n, c + 1)].Value2 = arr;
                        // Hyperbel bleibt mit der Pmax-Zelle verknüpft, auch wenn ausgedünnt
                        if (s == p.Hyperbel && pmaxRef != null)
                            ws.Range[Rg(5, c + 1, 4 + n, c + 1)].Formula = "=" + pmaxRef + "/(" + A(5, c) + fxs + ")" + fys;
                        series.Add(Tuple.Create(s, (object)ws.Range[Rg(5, c, 4 + n, c)], (object)ws.Range[Rg(5, c + 1, 4 + n, c + 1)]));
                        c += 3;
                    }
                    ws.Range[Rg(1, tc, 1, c - 2)].EntireColumn.ColumnWidth = 12;
                }
                else
                {
                    for (int i = 0; i < p.Data.Count; i++) series.Add(Tuple.Create(p.Data[i], (object)ws.Range[sx[i]], (object)ws.Range[sy[i]]));
                    if (hx != null) series.Add(Tuple.Create(p.Hyperbel, (object)ws.Range[hx], (object)ws.Range[hy]));
                }
                if (tx != null) series.Add(Tuple.Create(p.TangentLine, (object)ws.Range[tx], (object)ws.Range[ty]));

                // Diagramm allein auf dem ersten Blatt „Diagramm“, ab B2
                dynamic cws = wb.Worksheets.Add(ws);
                cws.Name = ChartSheetName;
                dynamic anchor = cws.Range["B2"];
                dynamic co = cws.ChartObjects().Add(anchor.Left, anchor.Top, 760, 500);
                dynamic ch = co.Chart;
                ch.ChartType = -4169;                       // xlXYScatter
                while (ch.SeriesCollection().Count > 0) ch.SeriesCollection(1).Delete();
                foreach (var s in series) AddSeries(ch, s.Item2, s.Item3, s.Item1, p.MarkerSize);

                ch.PlotVisibleOnly = false;                  // ausgeblendete Zeilen bleiben im Diagramm
                ch.HasTitle = p.Title.Length > 0;
                if (p.Title.Length > 0)
                {
                    ch.ChartTitle.Text = p.Title.StartsWith("=") ? " " + p.Title : p.Title;
                    ch.ChartTitle.Format.TextFrame2.TextRange.Font.Size = 15;
                    ch.ChartTitle.Format.TextFrame2.TextRange.Font.Bold = -1;
                }
                ch.HasLegend = p.ShowLegend;
                if (p.ShowLegend) ch.Legend.Position = -4107;   // unten
                Axis(ch.Axes(1), p.X, p.MinorGrid, Local(p.X.NumFormat(), dec, gen));
                Axis(ch.Axes(2), p.Y, p.MinorGrid, Local(p.Y.NumFormat(), dec, gen));

                ws.Activate();
                ws.Range["A1"].Select();
                cws.Activate();
                cws.Range["A1"].Select();
                wb.SaveAs(target, 51);                       // .xlsx
                wb.Close(false);
            }
            finally
            {
                try { xl.Quit(); } catch { }
                Marshal.FinalReleaseComObject(xl);
                xl = null;
                GC.Collect();
                GC.WaitForPendingFinalizers();
            }
        }

        static void AddSeries(dynamic ch, object xr, object yr, Series s, int size)
        {
            dynamic r = ch.SeriesCollection().NewSeries();
            r.Name = s.Name.StartsWith("=") ? " " + s.Name : s.Name;   // "=..." wäre sonst ein Zellbezug
            r.XValues = xr;
            r.Values = yr;
            int rgb = Rgb(s.Color);
            if (s.IsLine)
            {
                r.ChartType = 74;                            // xlXYScatterLinesNoMarkers
                r.MarkerStyle = -4142;
                r.Format.Line.Visible = -1;
                r.Format.Line.ForeColor.RGB = rgb;
                r.Format.Line.Weight = 2.25;
            }
            else
            {
                r.ChartType = -4169;                         // nur Punkte, keine Linie
                r.Format.Line.Visible = 0;
                r.MarkerStyle = 8;                           // Kreis
                r.MarkerSize = size;
                r.MarkerBackgroundColor = rgb;
                r.MarkerForegroundColor = rgb;
            }
        }

        static string Local(string fmt, string dec, string gen) { return fmt == "General" ? gen : fmt.Replace(".", dec); }

        static void Axis(dynamic a, AxisCfg c, bool minor, string fmtLocal)
        {
            if (c.Log) { a.ScaleType = -4133; a.LogBase = 10; }
            // Reihenfolge Max-Min-Max, damit Excel keinen Zwischenzustand Min > Max ablehnt
            a.MaximumScale = c.Max; a.MinimumScale = c.Min; a.MaximumScale = c.Max;
            if (!c.Log) { a.MajorUnit = c.Step; a.MinorUnit = c.Step / c.MinorDiv(); }
            a.HasTitle = c.Label.Length > 0;
            if (c.Label.Length > 0)
            {
                a.AxisTitle.Text = c.Label.StartsWith("=") ? " " + c.Label : c.Label;
                a.AxisTitle.Format.TextFrame2.TextRange.Font.Size = 11;
                a.AxisTitle.Format.TextFrame2.TextRange.Font.Bold = -1;
            }
            a.TickLabels.NumberFormatLocal = fmtLocal;
            a.TickLabels.Font.Size = 10;
            a.TickLabelPosition = -4134;                     // Beschriftung am Rand, Achse selbst bei 0
            a.MajorTickMark = 3;                             // außen
            a.Format.Line.Visible = -1;
            a.Format.Line.ForeColor.RGB = 0x808080;
            a.HasMajorGridlines = true;
            a.MajorGridlines.Format.Line.ForeColor.RGB = 0xD9D9D9;
            a.HasMinorGridlines = minor;
            if (minor) a.MinorGridlines.Format.Line.ForeColor.RGB = 0xF0F0F0;
        }
    }

    class MainWindow
    {
        public readonly Window Win;
        readonly PlotView plot = new PlotView();
        Dataset ds;
        Plan plan;
        bool suppress, busy;
        string lastSaved;

        ComboBox XCol, XUnit, YUnit, PointSize, Density;
        StackPanel YCols;
        TextBox TitleBox, XLabel, XMin, XMax, XStep, YLabel, YMin, YMax, YStep, PmaxBox;
        CheckBox XLog, YLog, MinorGrid, LegendBox, TangentBox, OpenAfter;
        TextBlock DropTitle, DropSub, Status, ExtraInfo, StepInfo;
        Button BtnCreate, BtnFolder, XAuto, YAuto;
        Grid DropZone;
        Rectangle DropRect;
        Border PreviewHost;
        FrameworkElement PreviewEmpty;
        Hyperlink CopyLink, SourceLink;
        ToggleButton ThemeToggle;
        int statusKind;
        string xSym = "", ySym = "";

        // Farben für hell und dunkel: Name, hell, dunkel. Die Vorschau (PlotView) malt immer weiß wie in Excel.
        static readonly string[][] ThemeColors = {
            new[] { "Bg", "#F3F5F9", "#111827" }, new[] { "CardBg", "#FFFFFF", "#1A2231" }, new[] { "CardLine", "#E3E7EE", "#2A3445" },
            new[] { "Heading", "#111827", "#F3F4F6" }, new[] { "Text", "#1F2937", "#E5E7EB" }, new[] { "SubText", "#374151", "#D1D5DB" },
            new[] { "Muted", "#6B7280", "#9CA3AF" }, new[] { "Faint", "#9CA3AF", "#7C8798" }, new[] { "Line", "#D5DAE3", "#374151" },
            new[] { "LineHover", "#AEB7C4", "#4B5563" }, new[] { "Input", "#FFFFFF", "#111827" }, new[] { "Disabled", "#F3F4F6", "#1F2937" },
            new[] { "DropLine", "#A9B4C4", "#475569" }, new[] { "DropOver", "#F2F6FE", "#1B2A47" }, new[] { "CheckLine", "#B6BFCC", "#4B5563" },
            new[] { "Soft", "#EEF3FE", "#1E2B47" }, new[] { "SoftText", "#2459C4", "#8AB4FF" }, new[] { "Secondary", "#E8EDF5", "#273244" },
            new[] { "ItemHover", "#F0F4FC", "#243049" }, new[] { "ItemSel", "#E2EAFD", "#26375A" }, new[] { "Scroll", "#C9CFD8", "#374151" },
            new[] { "Bad", "#DC2626", "#F87171" }, new[] { "Ok", "#15803D", "#4ADE80" } };
        const string SettingsKey = @"Software\J4NN1KLA5\LTspiceToExcel";

        [DllImport("dwmapi.dll")]
        static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int value, int size);

        void ApplyTheme(bool dark)
        {
            foreach (string[] c in ThemeColors) Win.Resources[c[0]] = new SolidColorBrush(Plan.C(dark ? c[2] : c[1]));
            ThemeToggle.IsChecked = dark;
            // dunkle Titelleiste (Windows 10 20H1 und neuer); ältere Windows ignorieren das einfach
            int on = dark ? 1 : 0;
            try { DwmSetWindowAttribute(new System.Windows.Interop.WindowInteropHelper(Win).EnsureHandle(), 20, ref on, 4); } catch { }
        }

        // eigene Wahl aus der Registry, sonst die Windows-Einstellung „App-Modus“
        static bool StartDark()
        {
            try
            {
                using (var k = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(SettingsKey))
                {
                    string v = k == null ? null : k.GetValue("Theme") as string;
                    if (v == "dark" || v == "light") return v == "dark";
                }
                using (var k = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"))
                {
                    object v = k == null ? null : k.GetValue("AppsUseLightTheme");
                    return v is int && (int)v == 0;
                }
            }
            catch { return false; }
        }

        T F<T>(string name) { return (T)Win.FindName(name); }

        public MainWindow()
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            using (Stream s = asm.GetManifestResourceStream("MainWindow.xaml")) Win = (Window)XamlReader.Load(s);
            using (Stream s = asm.GetManifestResourceStream("app.ico"))
                if (s != null) Win.Icon = BitmapFrame.Create(s, BitmapCreateOptions.None, BitmapCacheOption.OnLoad);

            XCol = F<ComboBox>("XCol"); XUnit = F<ComboBox>("XUnit"); YUnit = F<ComboBox>("YUnit"); PointSize = F<ComboBox>("PointSize"); Density = F<ComboBox>("Density");
            YCols = F<StackPanel>("YCols");
            TitleBox = F<TextBox>("TitleBox"); XLabel = F<TextBox>("XLabel"); XMin = F<TextBox>("XMin"); XMax = F<TextBox>("XMax");
            XStep = F<TextBox>("XStep"); YLabel = F<TextBox>("YLabel"); YMin = F<TextBox>("YMin"); YMax = F<TextBox>("YMax");
            YStep = F<TextBox>("YStep"); PmaxBox = F<TextBox>("PmaxBox");
            XLog = F<CheckBox>("XLog"); YLog = F<CheckBox>("YLog"); MinorGrid = F<CheckBox>("MinorGrid"); LegendBox = F<CheckBox>("LegendBox");
            TangentBox = F<CheckBox>("TangentBox"); OpenAfter = F<CheckBox>("OpenAfter");
            DropTitle = F<TextBlock>("DropTitle"); DropSub = F<TextBlock>("DropSub"); Status = F<TextBlock>("Status");
            ExtraInfo = F<TextBlock>("ExtraInfo"); StepInfo = F<TextBlock>("StepInfo");
            BtnCreate = F<Button>("BtnCreate"); BtnFolder = F<Button>("BtnFolder"); XAuto = F<Button>("XAuto"); YAuto = F<Button>("YAuto");
            DropZone = F<Grid>("DropZone"); DropRect = F<Rectangle>("DropRect");
            PreviewHost = F<Border>("PreviewHost"); PreviewEmpty = F<FrameworkElement>("PreviewEmpty");
            CopyLink = F<Hyperlink>("CopyLink"); SourceLink = F<Hyperlink>("SourceLink");
            ThemeToggle = F<ToggleButton>("ThemeToggle");

            ApplyTheme(StartDark());
            ThemeToggle.Click += (s, e) =>
            {
                bool dark = ThemeToggle.IsChecked == true;
                ApplyTheme(dark);
                Highlight(false);
                SetStatus(Status.Text, statusKind);
                try { using (var k = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(SettingsKey)) k.SetValue("Theme", dark ? "dark" : "light"); } catch { }
            };

            PreviewHost.Child = plot;
            for (int i = 2; i <= 8; i++) PointSize.Items.Add(i.ToString());
            PointSize.SelectedIndex = 1;
            foreach (string s in new[] { "Alle Messpunkte", "Fein ausgedünnt", "Mittel ausgedünnt", "Grob ausgedünnt" }) Density.Items.Add(s);
            Density.SelectedIndex = 0;

            // Datei per Ziehen oder Klick laden
            Win.PreviewDragOver += (s, e) => { e.Effects = e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None; e.Handled = true; Highlight(true); };
            Win.PreviewDragLeave += (s, e) => Highlight(false);
            Win.PreviewDrop += (s, e) =>
            {
                Highlight(false);
                var files = e.Data.GetData(DataFormats.FileDrop) as string[];
                if (files != null && files.Length > 0) LoadFile(files[0]);
                e.Handled = true;
            };
            DropZone.MouseLeftButtonUp += (s, e) => OpenDialog();
            DropZone.MouseEnter += (s, e) => DropRect.Stroke = (Brush)Win.FindResource("Accent");
            DropZone.MouseLeave += (s, e) => Highlight(false);

            XCol.SelectionChanged += (s, e) => { if (!suppress) OnXChanged(); };
            XUnit.SelectionChanged += (s, e) => { if (!suppress) { AutoAxis(true, true, false); Refresh(); } };
            YUnit.SelectionChanged += (s, e) => { if (!suppress) { AutoAxis(false, true, false); Refresh(); } };
            RoutedEventHandler xl = (s, e) => { if (!suppress) { AutoAxis(true, true, false); Refresh(); } };
            RoutedEventHandler yl = (s, e) => { if (!suppress) { AutoAxis(false, true, false); Refresh(); } };
            XLog.Checked += xl; XLog.Unchecked += xl; YLog.Checked += yl; YLog.Unchecked += yl;
            XAuto.Click += (s, e) => { AutoAxis(true, false, true); SmartZoom(false); Refresh(); };
            YAuto.Click += (s, e) => { AutoAxis(false, false, true); SmartZoom(false); Refresh(); };

            PmaxBox.TextChanged += (s, e) => { if (!suppress) { SmartZoom(false); Refresh(); } };
            foreach (TextBox tb in new[] { TitleBox, XLabel, XMin, XMax, XStep, YLabel, YMin, YMax, YStep })
                tb.TextChanged += (s, e) => { if (!suppress) Refresh(); };
            foreach (CheckBox cb in new[] { MinorGrid, LegendBox, TangentBox })
            {
                cb.Checked += (s, e) => Refresh();
                cb.Unchecked += (s, e) => Refresh();
            }
            PointSize.SelectionChanged += (s, e) => Refresh();
            Density.SelectionChanged += (s, e) => Refresh();

            BtnCreate.Click += (s, e) => Create();
            BtnFolder.Click += (s, e) => { if (lastSaved != null) Process.Start("explorer.exe", "/select,\"" + lastSaved + "\""); };
            System.Windows.Navigation.RequestNavigateEventHandler nav = (s, e) => { Process.Start(new ProcessStartInfo(e.Uri.AbsoluteUri) { UseShellExecute = true }); e.Handled = true; };
            CopyLink.RequestNavigate += nav; SourceLink.RequestNavigate += nav;
        }

        void Highlight(bool on)
        {
            DropRect.Stroke = (Brush)Win.FindResource(on || DropZone.IsMouseOver ? "Accent" : "DropLine");
            DropRect.Fill = (Brush)Win.FindResource(on ? "DropOver" : "CardBg");
        }

        void OpenDialog()
        {
            var dlg = new Microsoft.Win32.OpenFileDialog
            {
                Title = "LTspice-Textexport öffnen",
                Filter = "LTspice-Textexport (*.txt)|*.txt|Alle Dateien (*.*)|*.*"
            };
            if (ds != null) dlg.InitialDirectory = System.IO.Path.GetDirectoryName(ds.FilePath);
            if (dlg.ShowDialog(Win) == true) LoadFile(dlg.FileName);
        }

        void SetStatus(string text, int kind)
        {
            Status.Text = text;
            statusKind = kind;
            Status.Foreground = (Brush)Win.FindResource(kind < 0 ? "Bad" : kind > 0 ? "Ok" : "SubText");
        }

        public void LoadFile(string path)
        {
            Dataset d;
            try { d = Parser.Load(path); }
            catch (Exception ex) { SetStatus("Die Datei konnte nicht gelesen werden: " + ex.Message.Replace("\n", " "), -1); return; }
            ds = d;
            suppress = true;
            DropTitle.Text = System.IO.Path.GetFileName(path);
            DropSub.Text = ds.Analysis + "  ·  " + ds.PointCount.ToString("N0", Units.De) + " Werte"
                           + (ds.Blocks.Count > 1 ? "  ·  " + ds.Blocks.Count + " Kurven (.step)" : "");
            XCol.Items.Clear();
            YCols.Children.Clear();
            for (int j = 0; j < ds.Names.Count; j++)
            {
                string txt = ds.Names[j] + (ds.Units[j].Length > 0 ? "   [" + ds.Units[j] + "]" : "");
                XCol.Items.Add(txt);
                var cb = new CheckBox { Content = txt, Tag = j, IsChecked = j == DefaultY(ds) };
                cb.Checked += (s, e) => { if (!suppress) { AutoAxis(false, false, true); SmartZoom(false); Refresh(); } };
                cb.Unchecked += (s, e) => { if (!suppress) { AutoAxis(false, false, true); SmartZoom(false); Refresh(); } };
                YCols.Children.Add(cb);
            }
            XCol.SelectedIndex = 0;
            // dichte LTspice-Sweeps verschmelzen sonst zu einer Linie
            Density.SelectedIndex = ds.Blocks.Max(b => b.Rows.Count) > 300 ? 2 : 0;
            TitleBox.Text = System.IO.Path.GetFileNameWithoutExtension(path);
            StepInfo.Text = "Die Datei enthält " + ds.Blocks.Count + " Simulationsläufe (.step). Jeder Lauf wird eine eigene Kurve.";
            StepInfo.Visibility = ds.Blocks.Count > 1 ? Visibility.Visible : Visibility.Collapsed;
            suppress = false;
            PreviewEmpty.Visibility = Visibility.Collapsed;
            OnXChanged();
            SetStatus("Geladen: " + path, 0);
        }

        // Vorauswahl Y: Kollektorstrom bzw. Diodenstrom, sonst die erste veränderliche Größe mit anderer Einheit als x
        static int DefaultY(Dataset d)
        {
            for (int j = 1; j < d.Names.Count; j++) if (Regex.IsMatch(d.Names[j], @"^(Ic|Id)\(|^I\(D", RegexOptions.IgnoreCase)) return j;
            for (int j = 1; j < d.Names.Count; j++)
            {
                if (d.Units[j] == d.Units[0]) continue;
                double mn = double.MaxValue, mx = double.MinValue;
                foreach (Block b in d.Blocks) foreach (double[] r in b.Rows) { mn = Math.Min(mn, r[j]); mx = Math.Max(mx, r[j]); }
                if (mx > 0 && mx - mn > 0) return j;
            }
            return 1;
        }

        void OnXChanged()
        {
            suppress = true;
            int xc = XCol.SelectedIndex;
            foreach (CheckBox cb in YCols.Children)
            {
                bool isX = (int)cb.Tag == xc;
                if (isX) cb.IsChecked = false;
                cb.IsEnabled = !isX;
            }
            if (SelectedY().Count == 0)
                foreach (CheckBox cb in YCols.Children) if (cb.IsEnabled) { cb.IsChecked = true; break; }
            suppress = false;
            AutoAxis(true, false, true);
            AutoAxis(false, false, true);
            SmartZoom(true);
            Refresh();
        }

        List<int> SelectedY()
        {
            return YCols.Children.OfType<CheckBox>().Where(c => c.IsChecked == true && c.IsEnabled).Select(c => (int)c.Tag).ToList();
        }

        // Einheit, Beschriftung und Skalierung einer Achse aus den Daten vorschlagen
        void AutoAxis(bool isX, bool keepPrefix, bool autoLog, double fixLo = double.NaN, double fixHi = double.NaN)
        {
            if (ds == null) return;
            List<int> cols = isX ? new List<int> { XCol.SelectedIndex } : SelectedY();
            if (cols.Count == 0 || cols[0] < 0) return;
            ComboBox unitBox = isX ? XUnit : YUnit;
            CheckBox logBox = isX ? XLog : YLog;
            string unit = ds.Units[cols[0]];

            double min = double.MaxValue, max = double.MinValue, minPos = double.MaxValue, maxAbs = 0;
            foreach (Block b in ds.Blocks)
                foreach (double[] r in b.Rows)
                    foreach (int c in cols)
                    {
                        double v = r[c];
                        min = Math.Min(min, v); max = Math.Max(max, v); maxAbs = Math.Max(maxAbs, Math.Abs(v));
                        if (v > 0) minPos = Math.Min(minPos, v);
                    }

            if (!double.IsNaN(fixLo)) { min = fixLo; max = fixHi; maxAbs = Math.Max(Math.Abs(fixLo), Math.Abs(fixHi)); }
            bool was = suppress;
            suppress = true;
            if (autoLog) logBox.IsChecked = unit == "Hz" && minPos < double.MaxValue && min > 0 && max / minPos >= 100;
            bool log = logBox.IsChecked == true;
            int prefix = keepPrefix && unitBox.SelectedIndex >= 0 && Units.CanPrefix(unit) ? unitBox.SelectedIndex
                       : log ? Units.None : Units.AutoPrefix(unit, maxAbs);
            if (!keepPrefix && !log && prefix > 0 && Units.CanPrefix(unit))
            {
                // gerundetes Achsenende 1000 mA -> lieber 1 A
                double l0, h0, s0;
                Nice(min / Units.Factor[prefix], max / Units.Factor[prefix], out l0, out h0, out s0);
                if (Math.Max(Math.Abs(l0), Math.Abs(h0)) >= 1000 - 1e-9) prefix--;
            }
            unitBox.Items.Clear();
            if (Units.CanPrefix(unit)) { foreach (string p in Units.Prefix) unitBox.Items.Add(p + unit); unitBox.SelectedIndex = prefix; }
            else { unitBox.Items.Add(unit.Length > 0 ? unit : "–"); unitBox.SelectedIndex = 0; prefix = Units.None; }
            unitBox.IsEnabled = Units.CanPrefix(unit);

            var ax = new AxisCfg { Unit = unit, Prefix = prefix };
            string sym = Units.Symbol(ds.Names[cols[0]], unit);
            if (isX) xSym = sym; else ySym = sym;
            (isX ? XLabel : YLabel).Text = ax.UnitText.Length > 0 ? sym + " in " + ax.UnitText : sym;

            double f = ax.Factor;
            TextBox tMin = isX ? XMin : YMin, tMax = isX ? XMax : YMax, tStep = isX ? XStep : YStep;
            if (log)
            {
                if (minPos == double.MaxValue) { logBox.IsChecked = false; log = false; }
                else
                {
                    tMin.Text = Units.Fmt(Math.Pow(10, Math.Floor(Math.Log10(minPos / f) + 1e-9)));
                    tMax.Text = Units.Fmt(Math.Pow(10, Math.Ceiling(Math.Log10(max / f) - 1e-9)));
                    tStep.Text = "";
                }
            }
            if (!log)
            {
                double lo, hi, st;
                Nice(min / f, max / f, out lo, out hi, out st);
                tMin.Text = Units.Fmt(lo); tMax.Text = Units.Fmt(hi); tStep.Text = Units.Fmt(st);
            }
            tStep.IsEnabled = !log;
            suppress = was;
        }

        // Dioden/LEDs: Durchlassbereich zeigen, mit Pmax auf den zulässigen Bereich zoomen
        void SmartZoom(bool onLoad)
        {
            if (ds == null || ds.Blocks.Count != 1) return;
            List<int> ys = SelectedY();
            int xc = XCol.SelectedIndex;
            if (ys.Count != 1 || xc < 0 || ds.Units[xc] != "V" || ds.Units[ys[0]] != "A") return;
            int yc = ys[0];
            List<double[]> rows = ds.Blocks[0].Rows;
            double[] last = rows.OrderBy(r => r[xc]).Last();
            double xmax = last[xc], yEnd = last[yc];
            double rev = rows.Where(r => r[xc] <= 0).Select(r => Math.Abs(r[yc])).DefaultIfEmpty(0).Max();
            // Diode/LED: sperrt rückwärts und leitet vorwärts erst nach einem "toten" Spannungsbereich
            double dead = rows.Where(r => r[xc] > 0 && r[yc] < 0.01 * yEnd).Select(r => r[xc]).DefaultIfEmpty(0).Max();
            if (!(yEnd > 0) || rev > 0.01 * yEnd || dead < 0.08 * xmax) return;

            double yTop = yEnd, pm;
            if (Units.TryParse(PmaxBox.Text, out pm) && pm > 0)
            {
                double[] hit = rows.Where(r => r[xc] > 0).OrderBy(r => r[xc]).FirstOrDefault(r => r[xc] * r[yc] >= pm);
                if (hit != null) yTop = Math.Min(yEnd, 2 * hit[yc]);   // Schnittpunkt mit der Hyperbel liegt bei halber Höhe
            }
            double[] top = rows.Where(r => r[xc] > 0).OrderBy(r => r[xc]).FirstOrDefault(r => r[yc] >= yTop * 0.999);
            double xTop = top != null ? Math.Min(xmax, top[xc] * 1.1) : xmax;

            suppress = true;
            AutoAxis(true, false, false, 0, xTop);
            AutoAxis(false, false, false, 0, yTop);
            suppress = false;
        }

        static void Nice(double lo, double hi, out double min, out double max, out double step)
        {
            double span = hi - lo;
            // winzige Ausreißer um 0 (z. B. Sperrstrom) nicht als eigenen Bereich zeigen
            if (lo < 0 && -lo < 0.01 * span) lo = 0;
            if (hi > 0 && hi < 0.01 * span) hi = 0;
            if (lo > 0 && lo < 0.5 * (hi - lo)) lo = 0;
            if (hi < 0 && -hi < 0.5 * (hi - lo)) hi = 0;
            if (!(hi > lo)) { double d = Math.Abs(lo) > 0 ? Math.Abs(lo) * 0.1 : 1; lo -= d; hi += d; }
            double raw = (hi - lo) / 8, mag = Math.Pow(10, Math.Floor(Math.Log10(raw))), r = raw / mag;
            double nice = r <= 1 ? 1 : r <= 2 ? 2 : r <= 2.5 ? 2.5 : r <= 5 ? 5 : 10;
            step = nice * mag;
            min = Math.Floor(lo / step + 1e-9) * step;
            max = Math.Ceiling(hi / step - 1e-9) * step;
        }

        bool Num(TextBox tb, out double v, bool allowEmpty)
        {
            bool ok = Units.TryParse(tb.Text, out v) || (allowEmpty && tb.Text.Trim().Length == 0);
            tb.Tag = ok ? null : "Fehler";
            return ok;
        }

        AxisCfg ReadAxis(bool isX, int col, ref string err)
        {
            var a = new AxisCfg
            {
                Unit = ds.Units[col],
                Label = (isX ? XLabel : YLabel).Text.Trim(),
                Log = (isX ? XLog : YLog).IsChecked == true
            };
            ComboBox ub = isX ? XUnit : YUnit;
            a.Prefix = Units.CanPrefix(a.Unit) && ub.SelectedIndex >= 0 ? ub.SelectedIndex : Units.None;
            string n = isX ? "X" : "Y";
            bool ok = Num(isX ? XMin : YMin, out a.Min, false) & Num(isX ? XMax : YMax, out a.Max, false);
            if (!a.Log) ok &= Num(isX ? XStep : YStep, out a.Step, false);
            if (!ok) { err = err ?? "Bitte gültige Zahlen für die " + n + "-Achse eingeben."; return a; }
            if (a.Max <= a.Min) err = err ?? "Das Maximum der " + n + "-Achse muss größer als das Minimum sein.";
            else if (a.Log && a.Min <= 0) err = err ?? "Eine logarithmische " + n + "-Achse braucht ein Minimum größer 0.";
            else if (!a.Log && (a.Step <= 0 || (a.Max - a.Min) / a.Step > 200)) err = err ?? "Der Hauptschritt der " + n + "-Achse ist zu klein.";
            return a;
        }

        void Refresh()
        {
            if (ds == null || suppress) return;
            string err = null;
            List<int> ys = SelectedY();
            var p = new Plan { Ds = ds, XCol = XCol.SelectedIndex, YCols = ys };
            p.X = ReadAxis(true, p.XCol, ref err);
            if (ys.Count == 0) err = err ?? "Bitte mindestens eine Größe für die Y-Achse auswählen.";
            else p.Y = ReadAxis(false, ys[0], ref err);
            double pm;
            if (Num(PmaxBox, out pm, true) && PmaxBox.Text.Trim().Length > 0)
            {
                if (pm > 0) p.Pmax = pm; else { PmaxBox.Tag = "Fehler"; err = err ?? "Pmax muss größer 0 sein."; }
            }
            else if (PmaxBox.Tag != null) err = err ?? "Pmax ist keine gültige Zahl.";
            p.Title = TitleBox.Text.Trim();
            p.MarkerSize = PointSize.SelectedIndex + 2;
            p.MinorGrid = MinorGrid.IsChecked == true;
            p.Legend = LegendBox.IsChecked == true;
            p.Tangent = TangentBox.IsChecked == true;
            p.Thin = new[] { 0, 0.007, 0.013, 0.022 }[Math.Max(0, Density.SelectedIndex)];
            if (err == null) err = Limits(ds, ys.Count, p.Pmax, p.Tangent);

            if (err != null)
            {
                SetStatus(err, -1);
                plan = null;
                BtnCreate.IsEnabled = false;
                return;
            }
            p.Build();
            plan = p;
            ExtraInfo.Text = p.Info.Trim();
            ExtraInfo.Visibility = p.Info.Length > 0 ? Visibility.Visible : Visibility.Collapsed;
            plot.Plan = p;
            plot.InvalidateVisual();
            BtnCreate.IsEnabled = !busy;
            if (statusKind < 0)
                SetStatus("Bereit: " + ds.FilePath, 0);
        }

        // Grenzen von Excel: 255 Reihen je Diagramm, 1.048.576 Zeilen, 16.384 Spalten
        static string Limits(Dataset d, int ny, double pmax, bool tangent)
        {
            int series = d.Blocks.Count * ny + (double.IsNaN(pmax) ? 0 : 1) + (tangent ? 1 : 0);
            if (series > 255) return "Zu viele Kurven für ein Excel-Diagramm (" + series + ", höchstens 255). Bitte weniger Größen auswählen.";
            if (d.Blocks.Max(b => b.Rows.Count) + 2 > 1048576) return "Die Datei hat mehr Messpunkte, als ein Excel-Blatt Zeilen hat.";
            if (d.Blocks.Count * (ny + 2) + 8 + 3 * series > 16384) return "Zu viele Simulationsläufe für die Spalten eines Excel-Blatts.";
            return null;
        }

        void Create()
        {
            if (plan == null || busy) return;
            Plan p = plan;
            string dir = System.IO.Path.GetDirectoryName(ds.FilePath);
            string name = System.IO.Path.GetFileNameWithoutExtension(ds.FilePath);
            string target = System.IO.Path.Combine(dir, name + ".xlsx");
            for (int k = 2; File.Exists(target); k++) target = System.IO.Path.Combine(dir, name + " (" + k + ").xlsx");
            bool open = OpenAfter.IsChecked == true;

            busy = true;
            BtnCreate.IsEnabled = false;
            BtnCreate.Content = "Excel wird erstellt …";
            SetStatus("Excel erstellt die Tabelle und das Diagramm …", 0);
            Win.Cursor = Cursors.AppStarting;

            var th = new Thread(() =>
            {
                string error = null;
                try { ExcelExport.Run(p, target); }
                catch (Exception ex) { error = Unwrap(ex); }
                Win.Dispatcher.BeginInvoke(new Action(() => Done(target, error, open)));
            });
            th.SetApartmentState(ApartmentState.STA);
            th.IsBackground = true;
            th.Start();
        }

        static string Unwrap(Exception ex)
        {
            while (ex.InnerException != null) ex = ex.InnerException;
            return ex.Message;
        }

        void Done(string target, string error, bool open)
        {
            busy = false;
            Win.Cursor = null;
            BtnCreate.Content = "Excel-Datei erstellen";
            BtnCreate.IsEnabled = plan != null;
            if (error != null) { SetStatus("Fehler beim Erstellen: " + error, -1); return; }
            lastSaved = target;
            BtnFolder.Visibility = Visibility.Visible;
            SetStatus("Gespeichert: " + target, 1);
            if (open)
            {
                try { Process.Start(new ProcessStartInfo(target) { UseShellExecute = true }); }
                catch (Exception ex) { SetStatus("Gespeichert, aber Excel ließ sich nicht öffnen: " + ex.Message, -1); }
            }
        }
    }

    static class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            var app = new Application { ShutdownMode = ShutdownMode.OnMainWindowClose };
            app.DispatcherUnhandledException += (s, e) =>
            {
                MessageBox.Show(e.Exception.Message, "LTspice to Excel", MessageBoxButton.OK, MessageBoxImage.Error);
                e.Handled = true;
            };
            var mw = new MainWindow();
            if (args.Length > 0 && File.Exists(args[0])) mw.LoadFile(args[0]);
            app.Run(mw.Win);
        }
    }
}
