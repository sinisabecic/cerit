// Cer IT 4.9.0: uredjivac koda (oblik ispisa) - AvalonEdit (MIT) sa dodacima: brojevi redova, boje XML-a, sazimanje oznaka,
// slike i skripte u kodu sazete u kratku oznaku, sve pojave trazenog teksta obojene, red sa greskom, prelom dugih redova.
// Prevodi se zajedno sa AvalonEdit izvorom u resursi\CerKod.dll.gz (alati\Build-Editor.ps1).
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Markup;
using System.Windows.Media;
using System.Windows.Threading;
using System.Xml;
using ICSharpCode.AvalonEdit;
using ICSharpCode.AvalonEdit.Document;
using ICSharpCode.AvalonEdit.Folding;
using ICSharpCode.AvalonEdit.Highlighting;
using ICSharpCode.AvalonEdit.Highlighting.Xshd;
using ICSharpCode.AvalonEdit.Rendering;

namespace Cer {
    public class CodeBox : TextEditor {
        readonly FoldingManager folds;
        readonly DispatcherTimer foldTimer;
        readonly FindRenderer find;
        readonly ErrorRenderer err;
        readonly NameColorizer names;
        readonly IHighlightingDefinition xml;
        public event EventHandler ViewChanged;                 // kursor, oznaceno ili velicina slova
        public const double DefaultSize = 12.5;

        public CodeBox() {
            Resources.MergedDictionaries.Add(LoadStyles());
            Style = (Style)Resources[typeof(TextEditor)];
            TextArea.Style = (Style)Resources[typeof(ICSharpCode.AvalonEdit.Editing.TextArea)];
            ShowLineNumbers = true;
            FontFamily = new FontFamily("Cascadia Mono, Consolas, Courier New");
            FontSize = DefaultSize;
            HorizontalScrollBarVisibility = ScrollBarVisibility.Auto;
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto;
            Options.IndentationSize = 2;
            Options.ConvertTabsToSpaces = true;
            Options.EnableHyperlinks = false;
            Options.EnableEmailHyperlinks = false;
            Options.HighlightCurrentLine = true;
            Options.InheritWordWrapIndentation = true;
            Options.WordWrapIndentation = 28;
            using (Stream s = typeof(CodeBox).Assembly.GetManifestResourceStream("CerKod.Xml.xshd"))
            using (XmlReader r = XmlReader.Create(s)) xml = HighlightingLoader.Load(r, HighlightingManager.Instance);
            SyntaxHighlighting = xml;
            names = new NameColorizer();
            TextArea.TextView.LineTransformers.Add(names);
            find = new FindRenderer(this); err = new ErrorRenderer(this);
            TextArea.TextView.BackgroundRenderers.Add(err);
            TextArea.TextView.BackgroundRenderers.Add(find);
            folds = FoldingManager.Install(TextArea);
            foldTimer = new DispatcherTimer(DispatcherPriority.Background); foldTimer.Interval = TimeSpan.FromMilliseconds(350);
            foldTimer.Tick += delegate { foldTimer.Stop(); UpdateFolds(); };
            TextChanged += delegate { if (err.Line > 0) SetError(0); foldTimer.Stop(); foldTimer.Start(); };
            TextArea.Caret.PositionChanged += delegate { Raise(); };
            TextArea.SelectionChanged += delegate { Raise(); };
            PreviewMouseWheel += delegate (object o, MouseWheelEventArgs e) {
                if ((Keyboard.Modifiers & ModifierKeys.Control) == 0) return;
                Zoom(e.Delta > 0 ? 1 : -1); e.Handled = true;
            };
        }
        void Raise() { EventHandler h = ViewChanged; if (h != null) h(this, EventArgs.Empty); }

        static ResourceDictionary LoadStyles() {
            using (Stream s = typeof(CodeBox).Assembly.GetManifestResourceStream("CerKod.Stil.xaml"))
            using (StreamReader r = new StreamReader(s, Encoding.UTF8))
                return (ResourceDictionary)XamlReader.Parse(r.ReadToEnd().Replace("__ASM__", typeof(CodeBox).Assembly.GetName().Name));
        }

        // ---------- izgled ----------
        // boje: tekst, pozadina, brojevi, red, oznaka (tag), atribut, vrijednost, komentar, entitet, naziv (Name), akcent, izbor, greska
        public void SetColors(string[] c) {
            Foreground = B(c[0]); Background = B(c[1]); LineNumbersForeground = B(c[2]);
            TextArea.TextView.CurrentLineBackground = B(c[3]); TextArea.TextView.CurrentLineBorder = P("#00000000");
            Set("XmlTag", c[4]); Set("XmlDeclaration", c[2]); Set("DocType", c[2]); Set("AttributeName", c[5]); Set("AttributeValue", c[6]);
            Set("Comment", c[7]); Set("CData", c[7]); Set("Entity", c[8]); Set("BrokenEntity", c[12]);
            names.Brush = B(c[9]);
            find.Brush = B(WithA(c[10], "44")); find.CurBrush = B(WithA(c[10], "99")); find.Pen = P(c[10]);
            TextArea.SelectionBrush = B(c[11]); TextArea.SelectionBorder = null; TextArea.SelectionForeground = null; TextArea.SelectionCornerRadius = 2;
            TextArea.Caret.CaretBrush = B(c[0]);
            err.Brush = B(WithA(c[12], "33")); err.Pen = P(c[12]);
            FoldingElementGenerator.TextBrush = B(c[10]);
            foreach (UIElement m in TextArea.LeftMargins) {
                FoldingMargin f = m as FoldingMargin; if (f == null) continue;
                f.FoldingMarkerBrush = B(c[2]); f.FoldingMarkerBackgroundBrush = B(c[1]);
                f.SelectedFoldingMarkerBrush = B(c[10]); f.SelectedFoldingMarkerBackgroundBrush = B(c[1]);
            }
            SyntaxHighlighting = null; SyntaxHighlighting = xml;                                   // ponovo oboji
            TextArea.TextView.LineTransformers.Remove(names); TextArea.TextView.LineTransformers.Add(names);
            TextArea.TextView.Redraw();
        }
        static string WithA(string hex, string a) { return "#" + a + hex.Substring(hex.Length - 6); }
        static Brush B(string hex) { SolidColorBrush b = new SolidColorBrush((Color)ColorConverter.ConvertFromString(hex)); b.Freeze(); return b; }
        static Pen P(string hex) { Pen p = new Pen(B(hex), 1); p.Freeze(); return p; }
        void Set(string name, string hex) {
            HighlightingColor h = xml.GetNamedColor(name); if (h == null) return;
            h.Foreground = new SimpleHighlightingBrush((Color)ColorConverter.ConvertFromString(hex));
        }
        public void Zoom(int dir) { FontSize = dir == 0 ? DefaultSize : Math.Max(8, Math.Min(30, FontSize + dir)); Raise(); }

        // ---------- tekst ----------
        // novi dokument (bez istorije) / izmjena koja ostaje u Ctrl+Z i ne pomjera pogled
        public void LoadCode(string t) { Text = t ?? ""; Document.UndoStack.ClearAll(); UpdateFolds(); CaretOffset = 0; ScrollToHome(); }
        public void SetCode(string t) {
            string o = Document.Text; t = t ?? ""; if (o == t) return;
            int a = 0, n = Math.Min(o.Length, t.Length); while (a < n && o[a] == t[a]) a++;
            int b = 0; while (b < n - a && o[o.Length - 1 - b] == t[t.Length - 1 - b]) b++;
            if (a > 0 && a < o.Length && o[a - 1] == '\r' && o[a] == '\n') a--;                    // CRLF se ne razdvaja
            if (b > 0 && o.Length - b > 0 && o[o.Length - b] == '\n' && o[o.Length - b - 1] == '\r') b--;
            Document.Replace(a, o.Length - a - b, t.Substring(a, t.Length - a - b));
            UpdateFolds();
        }
        public int LineOf(int offset) { return Document.GetLineByOffset(Math.Max(0, Math.Min(Document.TextLength, offset))).LineNumber; }
        public int ColumnOf(int offset) { offset = Math.Max(0, Math.Min(Document.TextLength, offset)); return offset - Document.GetLineByOffset(offset).Offset + 1; }
        // oznaci dio teksta i dovedi ga u vidno polje (i vodoravno)
        public void ShowRange(int start, int len) {
            start = Math.Max(0, Math.Min(Document.TextLength, start)); len = Math.Max(0, Math.Min(Document.TextLength - start, len));
            foreach (FoldingSection f in folds.AllFoldings) if (f.IsFolded && f.StartOffset < start + Math.Min(1, len) && f.EndOffset > start) f.IsFolded = false;
            Select(start, len);
            TextLocation l = Document.GetLocation(start);
            ScrollTo(l.Line, l.Column);
        }
        public void GoToLine(int n) {
            n = Math.Max(1, Math.Min(Document.LineCount, n)); DocumentLine l = Document.GetLineByNumber(n);
            TextArea.ClearSelection(); CaretOffset = l.Offset; ScrollTo(n, 1); TextArea.Focus();
        }

        // ---------- pretraga ----------
        public void SetFind(string q, int cur) { find.Q = q ?? ""; find.Cur = cur; TextArea.TextView.InvalidateLayer(KnownLayer.Selection); }
        public int CountOf(string q, int at, out int index) {
            index = 0; int n = 0; if (string.IsNullOrEmpty(q)) return 0;
            string t = Document.Text; int j = t.IndexOf(q, 0, StringComparison.OrdinalIgnoreCase);
            while (j >= 0) { n++; if (j == at) index = n; j = t.IndexOf(q, j + q.Length, StringComparison.OrdinalIgnoreCase); }
            return n;
        }
        public int[] Count(string q, int at) { int i; int n = CountOf(q, at, out i); return new int[] { i, n }; }
        // zamjena svih pojava (jedan korak u Ctrl+Z)
        public int ReplaceAll(string q, string to) {
            if (string.IsNullOrEmpty(q)) return 0;
            string t = Document.Text; StringBuilder sb = new StringBuilder(t.Length); int p = 0, n = 0, j;
            while ((j = t.IndexOf(q, p, StringComparison.OrdinalIgnoreCase)) >= 0) { sb.Append(t, p, j - p).Append(to); p = j + q.Length; n++; }
            if (n == 0) return 0;
            sb.Append(t, p, t.Length - p); SetCode(sb.ToString()); return n;
        }

        // ---------- greska ----------
        public void SetError(int line) { err.Line = line; TextArea.TextView.InvalidateLayer(KnownLayer.Selection); }
        // red i opis prve greske XML-a (0 = ispravan)
        public static object[] CheckXml(string t) {
            try { using (XmlReader r = XmlReader.Create(new StringReader(t), Rd())) while (r.Read()) { } return new object[] { 0, "" }; }
            catch (XmlException x) { return new object[] { x.LineNumber, x.Message }; }
        }
        static XmlReaderSettings Rd() { XmlReaderSettings s = new XmlReaderSettings(); s.CheckCharacters = false; s.DtdProcessing = DtdProcessing.Ignore; return s; }

        // ---------- formatiranje ----------
        // Mijenja samo praznine izmedju oznaka (uvlacenje 2 znaka, svaka oznaka u svom redu) i prelome izmedju atributa. Vrijednosti
        // atributa i tekst ostaju bajt za bajt. null = kod nije ispravan ili oznake imaju tekst izmedju (tada se ne dira).
        public static string Format(string t) {
            if ((int)CheckXml(t)[0] != 0) return null;
            string nl = t.IndexOf("\r\n", StringComparison.Ordinal) >= 0 || t.IndexOf('\n') < 0 ? "\r\n" : "\n";
            StringBuilder sb = new StringBuilder(t.Length + 1024); int d = 0, i = 0; bool first = true;
            while (i < t.Length) {
                int lt = t.IndexOf('<', i); string gap = lt < 0 ? t.Substring(i) : t.Substring(i, lt - i);
                if (gap.Trim('\uFEFF', ' ', '\t', '\r', '\n').Length > 0) return null;
                if (first && gap.StartsWith("\uFEFF", StringComparison.Ordinal)) sb.Append('\uFEFF');
                if (lt < 0) break;
                string tag; int e;
                if (Is(t, lt, "<!--")) { e = t.IndexOf("-->", lt, StringComparison.Ordinal) + 3; tag = t.Substring(lt, e - lt); }
                else if (Is(t, lt, "<![CDATA[") || Is(t, lt, "<!DOCTYPE")) return null;
                else { e = TagEnd(t, lt); tag = Squeeze(t, lt, e); }
                bool close = tag.StartsWith("</", StringComparison.Ordinal), one = tag.EndsWith("/>", StringComparison.Ordinal) || tag[1] == '?' || tag[1] == '!';
                if (close) d--;
                if (!first) sb.Append(nl);
                sb.Append(' ', Math.Max(0, d) * 2).Append(tag); first = false;
                if (!close && !one) d++;
                i = e;
            }
            if (t.EndsWith("\n", StringComparison.Ordinal)) sb.Append(nl);
            string res = sb.ToString();
            return Same(t, res) ? res : null;
        }
        static bool Is(string t, int i, string s) { return string.CompareOrdinal(t, i, s, 0, s.Length) == 0; }
        static int TagEnd(string t, int i) {                   // kraj oznake (iza >), navodnici se postuju
            char q = '\0';
            for (; i < t.Length; i++) { char c = t[i]; if (q != '\0') { if (c == q) q = '\0'; } else if (c == '"' || c == '\'') q = c; else if (c == '>') return i + 1; }
            return t.Length;
        }
        static string Squeeze(string t, int a, int e) {        // praznine izmedju atributa = jedan razmak
            StringBuilder sb = new StringBuilder(e - a); char q = '\0'; bool sp = false;
            for (int i = a; i < e; i++) {
                char c = t[i];
                if (q != '\0') { sb.Append(c); if (c == q) q = '\0'; continue; }
                if (c == ' ' || c == '\t' || c == '\r' || c == '\n') { sp = true; continue; }
                if (sp) { if (c != '>' && c != '/' ) sb.Append(' '); sp = false; }
                if (c == '"' || c == '\'') q = c;
                sb.Append(c);
            }
            return sb.ToString();
        }
        static bool Same(string a, string b) {
            using (XmlReader x = XmlReader.Create(new StringReader(a.TrimStart('\uFEFF')), Rd())) using (XmlReader y = XmlReader.Create(new StringReader(b.TrimStart('\uFEFF')), Rd())) {
                while (true) {
                    bool p = Next(x), q = Next(y); if (p != q) return false; if (!p) return true;
                    if (x.NodeType != y.NodeType || x.Name != y.Name || x.Value != y.Value || x.AttributeCount != y.AttributeCount || x.IsEmptyElement != y.IsEmptyElement) return false;
                    for (int i = 0; i < x.AttributeCount; i++) { x.MoveToAttribute(i); y.MoveToAttribute(i); if (x.Name != y.Name || x.Value != y.Value) return false; }
                    x.MoveToElement(); y.MoveToElement();
                }
            }
        }
        static bool Next(XmlReader r) { while (r.Read()) if (r.NodeType != XmlNodeType.Whitespace && r.NodeType != XmlNodeType.SignificantWhitespace) return true; return false; }

        // ---------- sazimanje ----------
        // oznaka koja ima sadrzaj u vise redova; dug sadrzaj atributa (slika, skripta) je odmah sazet da se kod lakse cita
        struct Open { public string N; public int At; public string T; }
        public static List<NewFolding> FindFolds(string t) {
            List<NewFolding> l = new List<NewFolding>(); Stack<Open> st = new Stack<Open>(); int i = 0;
            while ((i = t.IndexOf('<', i)) >= 0) {
                if (Is(t, i, "<!--")) { int c = t.IndexOf("-->", i, StringComparison.Ordinal); if (c < 0) break; if (t.IndexOf('\n', i, c - i) >= 0) l.Add(Nf(i, c + 3, "<!-- … -->", false)); i = c + 3; continue; }
                int e = TagEnd(t, i);
                if (i + 1 >= t.Length) break;
                char k = t[i + 1];
                if (k == '/') {
                    string n = NameAt(t, i + 2);
                    while (st.Count > 0) { Open o = st.Pop(); if (o.N == n) { if (t.IndexOf('\n', o.At, i - o.At) >= 0) l.Add(Nf(o.At, e, o.T, false)); break; } }
                } else if (k != '?' && k != '!') {
                    string n = NameAt(t, i + 1);
                    if (e - i > 400) Attrs(t, i, e, l);
                    if (!(e >= 2 && t[e - 2] == '/')) { Open o; o.N = n; o.At = i; string on = Attr(t, i, Math.Min(e, i + 300), "Name"); o.T = "<" + n + (on.Length > 0 ? " " + on : "") + "> …"; st.Push(o); }
                }
                i = e;
            }
            l.Sort(delegate (NewFolding a, NewFolding b) { return a.StartOffset != b.StartOffset ? a.StartOffset.CompareTo(b.StartOffset) : b.EndOffset.CompareTo(a.EndOffset); });
            return l;
        }
        static NewFolding Nf(int a, int b, string n, bool closed) { NewFolding f = new NewFolding(a, b); f.Name = n; f.DefaultClosed = closed; return f; }
        static string NameAt(string t, int i) { int a = i; while (i < t.Length && t[i] != ' ' && t[i] != '>' && t[i] != '/' && t[i] != '\t' && t[i] != '\r' && t[i] != '\n') i++; return t.Substring(a, i - a); }
        static string Attr(string t, int a, int e, string n) {
            int i = t.IndexOf(" " + n + "=\"", a, e - a, StringComparison.Ordinal); if (i < 0) return "";
            i += n.Length + 3; int q = t.IndexOf('"', i); return q < 0 || q - i > 60 ? "" : t.Substring(i, q - i);
        }
        static void Attrs(string t, int a, int e, List<NewFolding> l) {
            int i = a;
            while (i < e) {
                int q = t.IndexOf('"', i, e - i); if (q < 0) return;
                int z = t.IndexOf('"', q + 1, e - q - 1); if (z < 0) return;
                int len = z - q - 1;
                if (len > 300) {
                    int b = q - 1; while (b > a && t[b] != ' ' && t[b] != '\n') b--; string n = t.Substring(b + 1, q - b - 2);
                    bool hex = true; for (int j = q + 1; j < q + 200; j++) if (!Uri.IsHexDigit(t[j])) { hex = false; break; }
                    if (hex) l.Add(Nf(q + 1, z, "slika ili podaci, " + Math.Max(1, len / 2048).ToString(CultureInfo.InvariantCulture) + " KB", true));
                    else {
                        int nl = 0, p = q; while ((p = t.IndexOf("&#10;", p + 1, z - p - 1, StringComparison.Ordinal)) >= 0) nl++;
                        if (nl == 0) { p = q; while ((p = t.IndexOf("&#13;", p + 1, z - p - 1, StringComparison.Ordinal)) >= 0) nl++; }
                        l.Add(Nf(q + 1, z, (n.StartsWith("ScriptText", StringComparison.Ordinal) ? "skripta" : "tekst") + ", redova: " + (nl + 1).ToString(CultureInfo.InvariantCulture), true));
                    }
                }
                i = z + 1;
            }
        }
        public void UpdateFolds() { foldTimer.Stop(); folds.UpdateFoldings(FindFolds(Document.Text), -1); }
        // sve oznake (osim korijena) sazete / otvorene; slike i skripte ostaju sazete
        public void FoldAll(bool on) {
            UpdateFolds(); bool root = true;
            foreach (FoldingSection f in folds.AllFoldings) {
                if (f.Title == null || !f.Title.StartsWith("<", StringComparison.Ordinal)) continue;
                if (root) { root = false; f.IsFolded = false; continue; }
                f.IsFolded = on;
            }
        }
        public int FoldCount { get { int n = 0; foreach (FoldingSection f in folds.AllFoldings) n++; return n; } }
        public int FoldedCount { get { int n = 0; foreach (FoldingSection f in folds.AllFoldings) if (f.IsFolded) n++; return n; } }

        sealed class NameColorizer : DocumentColorizingTransformer {
            static readonly Regex Rx = new Regex("(?<= Name=\")[^\"]*(?=\")"); public Brush Brush = Brushes.Orange;
            protected override void ColorizeLine(DocumentLine line) {
                int n = Math.Min(line.Length, 400); if (n < 8) return;
                Match m = Rx.Match(CurrentContext.Document.GetText(line.Offset, n)); if (!m.Success || m.Length == 0) return;
                ChangeLinePart(line.Offset + m.Index, line.Offset + m.Index + m.Length, delegate (VisualLineElement e) {
                    e.TextRunProperties.SetForegroundBrush(Brush); Typeface f = e.TextRunProperties.Typeface;
                    e.TextRunProperties.SetTypeface(new Typeface(f.FontFamily, f.Style, FontWeights.Bold, f.Stretch));
                });
            }
        }
        sealed class FindRenderer : IBackgroundRenderer {
            readonly CodeBox ed; public string Q = ""; public int Cur = -1; public Brush Brush, CurBrush; public Pen Pen;
            public FindRenderer(CodeBox e) { ed = e; }
            public KnownLayer Layer { get { return KnownLayer.Selection; } }
            public void Draw(TextView tv, DrawingContext dc) {
                if (Q.Length == 0 || Brush == null || !tv.VisualLinesValid || tv.VisualLines.Count == 0) return;
                int a = tv.VisualLines[0].FirstDocumentLine.Offset, z = tv.VisualLines[tv.VisualLines.Count - 1].LastDocumentLine.EndOffset, n = 0;
                string t = ed.Document.GetText(a, z - a); int j = 0;
                while (n < 500 && (j = t.IndexOf(Q, j, StringComparison.OrdinalIgnoreCase)) >= 0) {
                    BackgroundGeometryBuilder g = new BackgroundGeometryBuilder(); g.CornerRadius = 2; g.AlignToWholePixels = true;
                    TextSegment s = new TextSegment(); s.StartOffset = a + j; s.Length = Q.Length; g.AddSegment(tv, s);
                    Geometry q = g.CreateGeometry(); bool c = a + j == Cur;
                    if (q != null) dc.DrawGeometry(c ? CurBrush : Brush, c ? Pen : null, q);
                    j += Q.Length; n++;
                }
            }
        }
        sealed class ErrorRenderer : IBackgroundRenderer {
            readonly CodeBox ed; public int Line; public Brush Brush; public Pen Pen;
            public ErrorRenderer(CodeBox e) { ed = e; }
            public KnownLayer Layer { get { return KnownLayer.Selection; } }
            public void Draw(TextView tv, DrawingContext dc) {
                if (Line < 1 || Line > ed.Document.LineCount || Brush == null) return;
                tv.EnsureVisualLines(); VisualLine v = tv.GetVisualLine(Line); if (v == null) return;
                double y = v.GetTextLineVisualYPosition(v.TextLines[0], VisualYPosition.LineTop) - tv.VerticalOffset;
                dc.DrawRectangle(Brush, null, new Rect(0, y, Math.Max(0, tv.ActualWidth), v.Height));
                dc.DrawRectangle(Pen.Brush, null, new Rect(0, y, 3, v.Height));
            }
        }
    }
}
