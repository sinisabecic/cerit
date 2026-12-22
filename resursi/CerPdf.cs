using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
// PDF tabela bez stampaca (Posalji-Izvjestaje.ps1 1.28.0: isti izgled kao 1.26.0, racun i crtanje u C# - brzo i za 10.000+ redova;
// Cer IT 3.63.0: isti fajl u aplikaciji - resursi\CerPdf.cs - za Posalji na e-mail; 1.31.0 / 3.64.0: strana Analitika).
// Kolona: Head, Align (L / R / C), Pic (slika artikla), Wrap (dug tekst se lomi). Red: Band + Color (traka grupe) ili Cells
// (kod slike: kljuc slike), Bold i Colors po celiji.
public sealed class CerPdfCol { public string Head; public string Align; public bool Pic; public bool Wrap; }
public sealed class CerPdfRow { public string Band; public string Color; public string[] Cells; public bool[] Bold; public string[] Colors; }
public sealed class CerPdfOpt {
    public string Title; public string Sub; public string Firm; public string Right; public string Footer; public string Accent; public string Created;
    public bool Landscape; public double Font; public double PicPt;
    public string[] PicKeys; public byte[][] PicBytes;
    public CerPdfAna Ana;
    public CerPdfKpi[] Strip;
    // 1.33.0: obiljezje sektora - ikonica (SVG putanja 24 x 24, CerIcon) u krugu boje sektora pored naslova svake strane;
    // MarkWater = i veliki providni znak (vodeni zig) na svakoj strani
    public string MarkPath; public string MarkColor; public string MarkName; public bool MarkWater;
    // 1.37.0 / Cer IT 3.72.0: izgled tabele - zaglavlje (podloga, tekst, linija ispod; "" = bez podloge), naizmjenicni redovi
    // (ZebraBg; "" = bez), linije (Grid: -1 kao ranije, 0 bez, 1 izmedju redova, 2 mreza). Bez ovih polja izgled je kao ranije.
    public string HeadBg; public string HeadFg; public string HeadLine; public double HeadLineW; public string ZebraBg; public string GridColor; public int Grid = -1;
    // 1.38.0 / Cer IT 3.74.0: razmak u celiji (Pad, 0 = 3,2), okvir zaglavlja u boji linije (HeadBox), zaglavlje firme (logo JPEG i
    // tekst A / B iz Pantheona - kao na fakturama): FirmHead 0 bez, 1 prva strana, 2 svaka strana
    public double Pad; public bool HeadBox; public byte[] FirmLogo; public string FirmTextA; public string FirmTextB; public int FirmHead;
}
// 1.31.0 / Cer IT 3.64.0: Analitika na prvoj strani PDF-a (prije tabele) - kartice pokazatelja (prva istaknuta narandzastim prelazom)
// i grafikoni (bar, col, line, pie, doughnut). Vrijednosti i oznake su vec formatirane (PowerShell, isti format kao tabela).
// 1.32.0 / Cer IT 3.66.0: teme kartica - Pal (13 boja: Base, Deep, OnLbl, OnSub, OnBadge, Light, Dark, Line, Mark, MarkOff, Text, Border, Mid),
// Style (ISTAKNUTA, TONIRANE, SVE, MINIMAL), Radius (px kao u mejlu), NoMark (bez natpisa CEROVO), Bar (boja traka grafikona); kartica sa
// svojom paletom (Pal, npr. Zarada) je uvijek istaknuta. Strip (CerPdfOpt) = traka sa zaradom ispod naslova prve strane.
// Bez ovih polja izgled je kao 1.31.0.
public sealed class CerPdfKpi { public string Label; public string Value; public string Badge; public string Sub; public string[] Pal; }
public sealed class CerPdfChart { public string Type; public string Title; public string[] Cats; public double[] Vals; public string[] Labels; public bool Profit; }
public sealed class CerPdfAna {
    public string Title; public string Sub; public CerPdfKpi[] Kpis; public CerPdfChart[] Charts; public string[] Colors;
    public string[] Pal; public string Style; public double Radius; public bool NoMark; public string Bar; public string ProfitBar;
    // 1.33.0: obiljezje sektora na karticama: MarkStyle BEDZ (krug u uglu), VODENI (veliki providni znak), UZ_NAZIV, ZAGLAVLJE
    public string MarkPath; public string MarkColor; public string MarkName; public string MarkStyle;
}
public static class CerPdf {
    static int[] WR; static int[] WB; static Dictionary<int, int[]> Ext; static string EncDiff;
    static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
    // 1.30.0 / Cer IT 3.63.0: ugradjene sirine (Helvetica i Helvetica-Bold, Adobe AFM) - isti izvor u skripti i u Cer IT-u
    // (resursi\CerPdf.cs); Init sa drugim tabelama ih zamjenjuje.
    static readonly int[] DefWR = { 278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556,
        278, 278, 584, 584, 584, 556, 1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667,
        611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556, 333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833,
        556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584 };
    static readonly int[] DefWB = { 278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278, 556, 556, 556, 556, 556, 556, 556, 556, 556, 556,
        333, 333, 584, 584, 584, 611, 975, 722, 722, 722, 722, 667, 611, 778, 722, 278, 556, 722, 611, 833, 722, 778, 667, 778, 722, 667,
        611, 722, 667, 944, 667, 667, 611, 333, 278, 333, 584, 556, 333, 556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556, 278, 889,
        611, 611, 611, 611, 389, 556, 333, 611, 556, 778, 556, 556, 500, 389, 280, 389, 584 };
    // unicode, kod u fontu, sirina, sirina bold (C C c c D d su u /Differences fonta)
    static readonly int[] DefExt = { 0x0160, 0x8A, 667, 667, 0x0161, 0x9A, 500, 556, 0x017D, 0x8E, 611, 611, 0x017E, 0x9E, 500, 500,
        0x010C, 0x8D, 722, 722, 0x010D, 0x9D, 500, 556, 0x0106, 0x81, 722, 722, 0x0107, 0x90, 500, 556,
        0x0110, 0xD0, 722, 722, 0x0111, 0xF0, 556, 611, 0x20AC, 0x80, 556, 556, 0x2013, 0x96, 556, 556,
        0x2014, 0x97, 1000, 1000, 0x2026, 0x85, 1000, 1000, 0x00B7, 0xB7, 278, 278, 0x00B0, 0xB0, 400, 400,
        0x201E, 0x84, 333, 500, 0x201C, 0x93, 333, 500, 0x201D, 0x94, 333, 500, 0x2018, 0x91, 222, 278,
        0x2019, 0x92, 222, 278, 0x00D7, 0xD7, 584, 584, 0x2022, 0x95, 350, 350, 0x00A0, 0x20, 278, 278 };
    const string DefEnc = "/Differences [129 /Cacute 141 /Ccaron 144 /cacute 157 /ccaron 208 /Dcroat 240 /dcroat]";
    public static void EnsureInit() { if (WR == null) { Init(DefWR, DefWB, DefExt, DefEnc); } }
    // sirine 32..126 (regular, bold), dodatni znakovi: cetvorke (unicode, kod u fontu, sirina, sirina bold)
    public static void Init(int[] wr, int[] wb, int[] ext, string encDiff) {
        WR = wr; WB = wb; EncDiff = encDiff;
        Ext = new Dictionary<int, int[]>();
        for (int i = 0; i + 3 < ext.Length; i += 4) { Ext[ext[i]] = new int[] { ext[i + 1], ext[i + 2], ext[i + 3] }; }
    }
    public static int CharW(int c, bool bold) {
        if (c >= 32 && c <= 126) { return bold ? WB[c - 32] : WR[c - 32]; }
        int[] e;
        if (Ext.TryGetValue(c, out e)) { return bold ? e[2] : e[1]; }
        if (c == 0x2192) { return 917; }
        if (c >= 0xC0 && c <= 0x24F) {
            int b = (int)(((char)c).ToString().Normalize(NormalizationForm.FormD)[0]);
            if (b >= 32 && b <= 126) { return CharW(b, bold); }
        }
        return 556;
    }
    public static int RawW(string s, bool bold) {
        if (string.IsNullOrEmpty(s)) { return 0; }
        EnsureInit();
        int w = 0;
        for (int i = 0; i < s.Length; i++) { w += CharW((int)s[i], bold); }
        return w;
    }
    public static double TextW(string s, bool bold, double size) {
        if (string.IsNullOrEmpty(s)) { return 0.0; }
        return (double)RawW(s, bold) * size / 1000.0;
    }
    // tekst -> PDF string (bez zagrada): ASCII ostaje, ostalo oktalno po kodu fonta; nepoznat znak = ?
    public static string PdfStr(string s) {
        StringBuilder sb = new StringBuilder();
        if (s == null) { return ""; }
        EnsureInit();
        for (int i = 0; i < s.Length; i++) {
            char ch = s[i]; int c = (int)ch;
            if (c >= 32 && c <= 126) {
                if (ch == '(' || ch == ')' || ch == '\\') { sb.Append('\\'); }
                sb.Append(ch); continue;
            }
            if (c == 0x2192) { sb.Append("->"); continue; }
            int code = 63; int[] e;
            if (Ext.TryGetValue(c, out e)) { code = e[0]; }
            else if (c >= 0xA1 && c <= 0xFF && c != 0xD0 && c != 0xF0) { code = c; }
            else if (c == 9 || c == 10 || c == 13) { code = 32; }
            else if (c >= 0xC0 && c <= 0x24F) {
                int b = (int)(ch.ToString().Normalize(NormalizationForm.FormD)[0]);
                if (b >= 32 && b <= 126) { code = b; }
            }
            if (code >= 32 && code <= 126) { sb.Append((char)code); }
            else { sb.Append('\\').Append(Convert.ToString(code, 8).PadLeft(3, '0')); }
        }
        return sb.ToString();
    }
    // prelom teksta na sirinu w (rijeci; predugacka rijec se sijece), najvise max redova (zadnji sa ...)
    public static string[] SplitLines(string s, bool bold, double size, double w, int max) {
        List<string> outl = new List<string>();
        if (string.IsNullOrEmpty(s)) { return new string[0]; }
        foreach (string para in Regex.Split(s, "\r?\n")) {
            string line = "";
            foreach (string w0 in para.Split(' ')) {
                string word = w0;
                if (word.Length == 0) { continue; }
                string tr = line.Length > 0 ? line + " " + word : word;
                if (TextW(tr, bold, size) <= w) { line = tr; continue; }
                if (line.Length > 0) { outl.Add(line); line = ""; }
                while (TextW(word, bold, size) > w && word.Length > 1) {
                    int n = word.Length - 1;
                    while (n > 1 && TextW(word.Substring(0, n), bold, size) > w) { n--; }
                    outl.Add(word.Substring(0, n)); word = word.Substring(n);
                }
                line = word;
            }
            if (line.Length > 0 || outl.Count == 0) { outl.Add(line); }
        }
        if (outl.Count > max) {
            string[] keep = new string[max];
            for (int i = 0; i < max; i++) { keep[i] = outl[i]; }
            string last = keep[max - 1];
            while (last.Length > 1 && TextW(last + "\u2026", bold, size) > w) { last = last.Substring(0, last.Length - 1); }
            keep[max - 1] = last.TrimEnd() + "\u2026";
            return keep;
        }
        return outl.ToArray();
    }
    public static string Rgb(string hex) {
        string h = hex.TrimStart('#'); if (h.Length == 8) { h = h.Substring(2); }
        return (Convert.ToInt32(h.Substring(0, 2), 16) / 255.0).ToString("0.###", Inv) + " " +
               (Convert.ToInt32(h.Substring(2, 2), 16) / 255.0).ToString("0.###", Inv) + " " +
               (Convert.ToInt32(h.Substring(4, 2), 16) / 255.0).ToString("0.###", Inv);
    }
    // boja izmijesana sa bijelom (t = udio boje 0..1) - svijetla podloga trake grupe
    public static string Tint(string hex, double t) {
        string h = hex.TrimStart('#'); if (h.Length == 8) { h = h.Substring(2); }
        string[] p = new string[3];
        for (int i = 0; i < 3; i++) { p[i] = ((1 - t) + t * Convert.ToInt32(h.Substring(2 * i, 2), 16) / 255.0).ToString("0.###", Inv); }
        return p[0] + " " + p[1] + " " + p[2];
    }
    // JPEG: sirina, visina i broj komponenti iz SOF markera; null = nije JPEG koji PDF zna (DCTDecode)
    public static int[] JpegInfo(byte[] b) {
        if (b == null || b.Length < 4 || b[0] != 0xFF || b[1] != 0xD8) { return null; }
        int i = 2;
        while (i + 9 < b.Length) {
            if (b[i] != 0xFF) { i++; continue; }
            int m = b[i + 1];
            if (m == 0xD8 || m == 0x01 || (m >= 0xD0 && m <= 0xD7)) { i += 2; continue; }
            int len = ((int)b[i + 2] << 8) + (int)b[i + 3];
            if ((m >= 0xC0 && m <= 0xC3) || (m >= 0xC5 && m <= 0xC7) || (m >= 0xC9 && m <= 0xCB) || (m >= 0xCD && m <= 0xCF)) {
                int h = ((int)b[i + 5] << 8) + (int)b[i + 6]; int w = ((int)b[i + 7] << 8) + (int)b[i + 8]; int nc = (int)b[i + 9];
                if (w <= 0 || h <= 0 || (nc != 1 && nc != 3 && nc != 4)) { return null; }
                return new int[] { w, h, nc };
            }
            i += 2 + len;
        }
        return null;
    }
    static string F(double v) { return v.ToString("0.##", Inv); }
    static bool Has(string s) { return !string.IsNullOrEmpty(s); }
    static string Cell(CerPdfRow r, int c) { return (r.Cells != null && c < r.Cells.Length && r.Cells[c] != null) ? r.Cells[c] : ""; }
    public static byte[] Zlib(byte[] data) {
        using (MemoryStream ms = new MemoryStream()) {
            ms.WriteByte(0x78); ms.WriteByte(0x9C);
            using (DeflateStream ds = new DeflateStream(ms, CompressionMode.Compress, true)) { ds.Write(data, 0, data.Length); }
            uint a = 1, b = 0;
            for (int i = 0; i < data.Length; i++) { a = (a + data[i]) % 65521; b = (b + a) % 65521; }
            uint ad = (b << 16) | a;
            ms.WriteByte((byte)(ad >> 24)); ms.WriteByte((byte)(ad >> 16)); ms.WriteByte((byte)(ad >> 8)); ms.WriteByte((byte)ad);
            return ms.ToArray();
        }
    }
    sealed class Img { public byte[] Bytes; public int W; public int H; public int C; public string Name; public int Obj; }
    sealed class Meas { public string[][] Lines; public double H; }
    sealed class St {
        public List<StringBuilder> Pages = new List<StringBuilder>(); public StringBuilder Page; public double Y; public int Zebra;
    }
    sealed class Pg { public StringBuilder Sb; public double Y; }
    // Tabela u PDF fajl; vraca broj strana
    public static int Write(string path, IList<CerPdfCol> cols, IList<CerPdfRow> rows, CerPdfOpt o) {
        EnsureInit();
        double pw = o.Landscape ? 841.89 : 595.28; double ph = o.Landscape ? 595.28 : 841.89;
        double mg = 28.0; double fs = o.Font > 0 ? o.Font : 7.5; double lh = fs * 1.22; double pad = o.Pad > 0 ? o.Pad : 3.2;
        double avail = pw - 2 * mg;
        int n = cols.Count;
        double picPt = o.PicPt > 0 ? o.PicPt : 36;
        string accent = Has(o.Accent) ? o.Accent : "#0F7B8A";
        // sirine kolona (kao 1.26.0): prirodna sirina, najmanja (Wrap: do najduze rijeci / 44 pt), tvrda (najduza rijec);
        // kad ni najmanje ne staju: manja slova (po 0,5 pt, do 5,5 pt), pa manje slike, pa sve srazmjerno.
        // Sirina teksta je linearna u velicini slova: sirine (1/1000 em) se racunaju jednom, isti rezultat kao racun u svakom krugu.
        int[] maxRaw = new int[n]; int[] maxWord = new int[n]; int[] headWord = new int[n];
        for (int c = 0; c < n; c++) {
            CerPdfCol col = cols[c];
            if (col.Pic) { continue; }
            foreach (string wd in (col.Head ?? "").Split(' ')) { headWord[c] = Math.Max(headWord[c], RawW(wd, true)); }
            int cnt = 0;
            for (int ri = 0; ri < rows.Count; ri++) {
                CerPdfRow r = rows[ri];
                if (r.Band != null) { continue; }
                string t = Cell(r, c);
                if (t.Length > 0) {
                    maxRaw[c] = Math.Max(maxRaw[c], RawW(t, false));
                    if (col.Wrap) { foreach (string wd in t.Split(' ')) { maxWord[c] = Math.Max(maxWord[c], RawW(wd, false)); } }
                }
                if (++cnt > 4000) { break; }
            }
        }
        double[] nat = new double[n]; double[] min = new double[n]; double[] hard = new double[n];
        for (int tr = 0; tr < 14; tr++) {
            lh = fs * 1.22;
            nat = new double[n]; min = new double[n]; hard = new double[n];
            for (int c = 0; c < n; c++) {
                CerPdfCol col = cols[c];
                if (col.Pic) { nat[c] = picPt + 2 * pad; min[c] = nat[c]; hard[c] = nat[c]; continue; }
                double hw = Math.Max(0.0, headWord[c] > 0 ? (double)headWord[c] * fs / 1000.0 : 0.0);
                double cw = Math.Max(0.0, Math.Min(230.0, maxRaw[c] > 0 ? (double)maxRaw[c] * fs / 1000.0 : 0.0));
                double lw = col.Wrap ? Math.Max(0.0, Math.Min(70.0, maxWord[c] > 0 ? (double)maxWord[c] * fs / 1000.0 : 0.0)) : 0.0;
                nat[c] = Math.Ceiling(Math.Max(cw, hw) + 2 * pad + 1);
                min[c] = col.Wrap ? Math.Ceiling(Math.Max(hw, Math.Max(lw, Math.Min(cw, 44.0))) + 2 * pad + 1) : nat[c];
                min[c] = Math.Min(min[c], nat[c]);
                hard[c] = col.Wrap ? Math.Min(min[c], Math.Ceiling(Math.Max(hw, lw) + 2 * pad + 1)) : min[c];
            }
            double ms0 = 0; for (int c = 0; c < n; c++) { ms0 += min[c]; }
            if (ms0 <= avail) { break; }
            if (fs > 5.5) { fs = Math.Max(5.5, fs - 0.5); }
            else if (picPt > 24) { picPt = Math.Max(24.0, Math.Round(picPt * 0.8, 1)); }
            else { break; }
        }
        double[] wid = (double[])nat.Clone();
        double sum = 0; for (int c = 0; c < n; c++) { sum += wid[c]; }
        if (sum > avail) {
            double flex = 0.0; for (int c = 0; c < n; c++) { flex += wid[c] - min[c]; }
            double k = flex > 0 ? Math.Min(1.0, (sum - avail) / flex) : 0.0;
            for (int c = 0; c < n; c++) { wid[c] -= (wid[c] - min[c]) * k; }
            sum = 0; for (int c = 0; c < n; c++) { sum += wid[c]; }
            if (sum > avail) {
                flex = 0.0; for (int c = 0; c < n; c++) { flex += wid[c] - hard[c]; }
                k = flex > 0 ? Math.Min(1.0, (sum - avail) / flex) : 0.0;
                for (int c = 0; c < n; c++) { wid[c] -= (wid[c] - hard[c]) * k; }
                sum = 0; for (int c = 0; c < n; c++) { sum += wid[c]; }
            }
            if (sum > avail) {
                double fix = 0.0; for (int c = 0; c < n; c++) { if (cols[c].Pic) { fix += wid[c]; } }
                k = (avail - fix) / (sum - fix);
                for (int c = 0; c < n; c++) { if (!cols[c].Pic) { wid[c] *= k; } }
            }
        } else if (sum < avail) {
            List<int> wi = new List<int>();
            for (int c = 0; c < n; c++) { if (cols[c].Wrap) { wi.Add(c); } }
            if (wi.Count == 0) { for (int c = 0; c < n; c++) { if (!cols[c].Pic) { wi.Add(c); } } }
            double ws = 0.0; foreach (int c in wi) { ws += wid[c]; }
            if (ws > 0) { double extra = avail - sum; foreach (int c in wi) { wid[c] += extra * wid[c] / ws; } }
        }
        double[] xs = new double[n + 1]; xs[0] = mg;
        for (int c = 0; c < n; c++) { xs[c + 1] = xs[c] + wid[c]; }
        string[][] hLines = new string[n][];
        for (int c = 0; c < n; c++) { hLines[c] = SplitLines(cols[c].Head ?? "", true, fs, wid[c] - 2 * pad, 3); }
        int hRows = 1; for (int c = 0; c < n; c++) { hRows = Math.Max(hRows, hLines[c].Length); }
        double hdrH = hRows * lh + 2 * pad + 1;
        // slike: jedan XObject po kljucu (kljuc bez obzira na velika / mala slova)
        Dictionary<string, Img> imgs = new Dictionary<string, Img>(StringComparer.OrdinalIgnoreCase);
        List<string> imgOrder = new List<string>();
        if (o.PicKeys != null && o.PicBytes != null) {
            for (int i = 0; i < o.PicKeys.Length && i < o.PicBytes.Length; i++) {
                int[] ji = JpegInfo(o.PicBytes[i]);
                if (ji == null) { continue; }
                string key = o.PicKeys[i];
                if (!imgs.ContainsKey(key)) { imgOrder.Add(key); }
                imgs[key] = new Img { Bytes = o.PicBytes[i], W = ji[0], H = ji[1], C = ji[2], Name = "Im" + (imgs.ContainsKey(key) ? imgOrder.IndexOf(key) + 1 : imgs.Count + 1) };
            }
        }
        // 1.38.0: logo firme za zaglavlje (JPEG)
        Img firmImg = null;
        if (o.FirmHead > 0 && o.FirmLogo != null) {
            int[] fj = JpegInfo(o.FirmLogo);
            if (fj != null && fj[0] > 0 && fj[1] > 0) { firmImg = new Img { Bytes = o.FirmLogo, W = fj[0], H = fj[1], C = fj[2], Name = "ImFirma" }; imgs["\u0001CerFirma"] = firmImg; imgOrder.Add("\u0001CerFirma"); }
        }
        St st = new St();
        double bottom = ph - mg - 16;
        string title = o.Title ?? "";
        List<string[]> shades = new List<string[]>();                          // prelazi (/Sh0, /Sh1 ...): kartice analitike i traka zarade
        // zaglavlje strane: prva strana naslov, podnaslov, firma i linija; ostale kratko; vraca y ispod zaglavlja
        // 1.38.0: zaglavlje firme (kao na fakturama) - logo lijevo, tekst A (podebljano) i B desno, tanka linija ispod; vraca y ispod
        Func<StringBuilder, double, double> firm = delegate(StringBuilder sbp, double top) {
            bool on = o.FirmHead == 2 || (o.FirmHead == 1 && st.Pages.Count == 1);
            if (!on || (firmImg == null && !Has(o.FirmTextA) && !Has(o.FirmTextB))) { return top; }
            double lw = 0, lhH = 0;
            if (firmImg != null) { double sc = Math.Min(170.0 / firmImg.W, 44.0 / firmImg.H); lw = firmImg.W * sc; lhH = firmImg.H * sc; }
            double tw = avail - (lw > 0 ? lw + 24 : 0);
            string[] la = Has(o.FirmTextA) ? SplitLines(o.FirmTextA, true, 10.5, tw, 3) : new string[0];
            string[] lb = Has(o.FirmTextB) ? SplitLines(o.FirmTextB, false, 7.5, tw, 7) : new string[0];
            double th = la.Length * 13 + lb.Length * 9.6 + (la.Length > 0 && lb.Length > 0 ? 2 : 0);
            double h = Math.Max(lhH, th);
            if (firmImg != null) { sbp.Append("q ").Append(F(lw)).Append(" 0 0 ").Append(F(lhH)).Append(' ').Append(F(mg)).Append(' ').Append(F(ph - top - (h + lhH) / 2)).Append(" cm /").Append(firmImg.Name).Append(" Do Q\n"); }
            double ty = top + (h - th) / 2;
            foreach (string l in la) { ty += 13; double w = TextW(l, true, 10.5); sbp.Append("BT /F2 10.5 Tf ").Append(Rgb("#1F2328")).Append(" rg 1 0 0 1 ").Append(F(pw - mg - w)).Append(' ').Append(F(ph - ty + 2.6)).Append(" Tm (").Append(PdfStr(l)).Append(") Tj ET\n"); }
            if (la.Length > 0 && lb.Length > 0) { ty += 2; }
            foreach (string l in lb) { ty += 9.6; double w = TextW(l, false, 7.5); sbp.Append("BT /F1 7.5 Tf ").Append(Rgb("#5F6B76")).Append(" rg 1 0 0 1 ").Append(F(pw - mg - w)).Append(' ').Append(F(ph - ty + 2)).Append(" Tm (").Append(PdfStr(l)).Append(") Tj ET\n"); }
            double ly = top + h + 7;
            sbp.Append(Rgb("#D9DEE3")).Append(" RG 0.6 w ").Append(F(mg)).Append(' ').Append(F(ph - ly)).Append(" m ").Append(F(mg + avail)).Append(' ').Append(F(ph - ly)).Append(" l S\n");
            return ly + 12;
        };
        Func<StringBuilder, double> head = delegate(StringBuilder sbp) {
            double top = firm(sbp, mg);
            bool fh = top > mg;
            bool mark = Has(o.MarkPath) && Has(o.MarkColor);
            if (st.Pages.Count == 1) {
                // 1.33.0: znak sektora lijevo od naslova, naziv sektora iznad podnaslova
                double tx = mg;
                if (mark) { Badge(sbp, o.MarkPath, mg, top - 4, 26, ph, o.MarkColor, "#FFFFFF", 2.1); tx = mg + 33; }
                sbp.Append("BT /F2 15 Tf ").Append(Rgb("#1F2328")).Append(" rg 1 0 0 1 ").Append(F(tx)).Append(' ').Append(F(ph - top - 13)).Append(" Tm (").Append(PdfStr(title)).Append(") Tj ET\n");
                double ty = top + 18;
                if (mark && Has(o.MarkName)) {
                    ty += 10;
                    sbp.Append("BT /F2 7 Tf 0.6 Tc ").Append(Rgb(o.MarkColor)).Append(" rg 1 0 0 1 ").Append(F(tx)).Append(' ').Append(F(ph - ty)).Append(" Tm (").Append(PdfStr(o.MarkName.ToUpper(new CultureInfo("hr-HR")))).Append(") Tj 0 Tc ET\n");
                }
                if (Has(o.Sub)) {
                    foreach (string sl in SplitLines(o.Sub, false, 8.5, avail - 170 - (tx - mg), 3)) {
                        ty += 11;
                        sbp.Append("BT /F1 8.5 Tf ").Append(Rgb("#5F6B76")).Append(" rg 1 0 0 1 ").Append(F(tx)).Append(' ').Append(F(ph - ty)).Append(" Tm (").Append(PdfStr(sl)).Append(") Tj ET\n");
                    }
                }
                if (Has(o.Firm) && !fh) {
                    double fw = TextW(o.Firm, true, 9);
                    sbp.Append("BT /F2 9 Tf ").Append(Rgb(accent)).Append(" rg 1 0 0 1 ").Append(F(pw - mg - fw)).Append(' ').Append(F(ph - top - 11)).Append(" Tm (").Append(PdfStr(o.Firm)).Append(") Tj ET\n");
                }
                if (Has(o.Right)) {
                    double rw = TextW(o.Right, false, 8);
                    sbp.Append("BT /F1 8 Tf ").Append(Rgb("#5F6B76")).Append(" rg 1 0 0 1 ").Append(F(pw - mg - rw)).Append(' ').Append(F(ph - top - 24)).Append(" Tm (").Append(PdfStr(o.Right)).Append(") Tj ET\n");
                }
                ty += 8;
                sbp.Append(Rgb(accent)).Append(" rg ").Append(F(mg)).Append(' ').Append(F(ph - ty - 1.6)).Append(' ').Append(F(avail)).Append(" 1.6 re f\n");
                if (o.Strip != null && o.Strip.Length > 0) { return StripDraw(sbp, o.Strip, ph, mg, avail, ty + 9, shades) + 10; }
                return ty + 10;
            }
            double tx2 = mg;
            if (mark) { Badge(sbp, o.MarkPath, mg, top - 2.5, 12, ph, o.MarkColor, "#FFFFFF", 2.3); tx2 = mg + 16; }
            sbp.Append("BT /F2 8 Tf ").Append(Rgb("#5F6B76")).Append(" rg 1 0 0 1 ").Append(F(tx2)).Append(' ').Append(F(ph - top - 8)).Append(" Tm (").Append(PdfStr(title)).Append(") Tj ET\n");
            sbp.Append(Rgb(accent)).Append(" rg ").Append(F(mg)).Append(' ').Append(F(ph - top - 13)).Append(' ').Append(F(avail)).Append(" 0.8 re f\n");
            return top + 19;
        };
        Action colHead = null;
        Action startPage = delegate {
            StringBuilder sbp = new StringBuilder();
            st.Page = sbp; st.Pages.Add(sbp);
            st.Y = head(sbp);
            colHead();
        };
        colHead = delegate {
            StringBuilder sbp = st.Page;
            // zaglavlje kolona
            double yy = st.Y;
            string hbg = o.HeadBg == null ? "#EEF1F4" : o.HeadBg;
            if (hbg.Length > 0) { sbp.Append(Rgb(hbg)).Append(" rg ").Append(F(mg)).Append(' ').Append(F(ph - yy - hdrH)).Append(' ').Append(F(avail)).Append(' ').Append(F(hdrH)).Append(" re f\n"); }
            if (o.HeadBox) {
                sbp.Append(Rgb(Has(o.HeadLine) ? o.HeadLine : "#C9D0D6")).Append(" RG 0.7 w ");
                for (int c = 0; c <= n; c++) { sbp.Append(F(xs[c])).Append(' ').Append(F(ph - yy)).Append(" m ").Append(F(xs[c])).Append(' ').Append(F(ph - yy - hdrH)).Append(" l "); }
                sbp.Append(F(mg)).Append(' ').Append(F(ph - yy)).Append(" m ").Append(F(mg + avail)).Append(' ').Append(F(ph - yy)).Append(" l S\n");
            }
            else if (o.Grid == 2) {
                sbp.Append(Rgb(Has(o.GridColor) ? o.GridColor : "#D3D8DE")).Append(" RG 0.5 w ");
                for (int c = 0; c <= n; c++) { sbp.Append(F(xs[c])).Append(' ').Append(F(ph - yy)).Append(" m ").Append(F(xs[c])).Append(' ').Append(F(ph - yy - hdrH)).Append(" l "); }
                sbp.Append(F(mg)).Append(' ').Append(F(ph - yy)).Append(" m ").Append(F(mg + avail)).Append(' ').Append(F(ph - yy)).Append(" l S\n");
            }
            sbp.Append(Rgb(Has(o.HeadLine) ? o.HeadLine : "#C9D0D6")).Append(" RG ").Append(F(o.HeadLineW > 0 ? o.HeadLineW : 0.6)).Append(" w ").Append(F(mg)).Append(' ').Append(F(ph - yy - hdrH)).Append(" m ").Append(F(mg + avail)).Append(' ').Append(F(ph - yy - hdrH)).Append(" l S\n");
            for (int c = 0; c < n; c++) {
                string[] ln = hLines[c]; int li = 0;
                foreach (string t in ln) {
                    double tw = TextW(t, true, fs);
                    string al = cols[c].Align ?? "";
                    double tx = string.Equals(al, "R", StringComparison.OrdinalIgnoreCase) ? xs[c + 1] - pad - tw
                              : (string.Equals(al, "C", StringComparison.OrdinalIgnoreCase) || cols[c].Pic) ? xs[c] + (wid[c] - tw) / 2 : xs[c] + pad;
                    double bs = yy + pad + (hRows - ln.Length) * lh + li * lh + fs * 0.9;
                    sbp.Append("BT /F2 ").Append(F(fs)).Append(" Tf ").Append(Rgb(Has(o.HeadFg) ? o.HeadFg : "#2B3138")).Append(" rg 1 0 0 1 ").Append(F(tx)).Append(' ').Append(F(ph - bs)).Append(" Tm (").Append(PdfStr(t)).Append(") Tj ET\n");
                    li++;
                }
            }
            st.Y = yy + hdrH;
            st.Zebra = 0;
        };
        Func<CerPdfRow, Meas> measure = delegate(CerPdfRow r) {
            string[][] cl = new string[n][];
            double rhMax = lh;
            for (int c = 0; c < n; c++) {
                if (cols[c].Pic) { string pk = Cell(r, c); if (pk.Length > 0 && imgs.ContainsKey(pk)) { rhMax = Math.Max(rhMax, picPt); } continue; }
                string t = Cell(r, c);
                string[] lines = t.Length == 0 ? new string[0] : SplitLines(t, false, fs, wid[c] - 2 * pad, cols[c].Wrap ? 4 : 2);
                cl[c] = lines;
                rhMax = Math.Max(rhMax, lines.Length * lh);
            }
            Meas m = new Meas(); m.Lines = cl; m.H = rhMax + 2 * pad;
            return m;
        };
        // analitika na prvoj strani; tabela ispod nje ako ima mjesta (zaglavlje i bar par redova), inace na sljedecoj strani
        if (o.Ana != null && ((o.Ana.Kpis != null && o.Ana.Kpis.Length > 0) || (o.Ana.Charts != null && o.Ana.Charts.Length > 0))) {
            Func<Pg> newPage = delegate {
                StringBuilder sbp = new StringBuilder();
                st.Page = sbp; st.Pages.Add(sbp);
                Pg pg = new Pg(); pg.Sb = sbp; pg.Y = head(sbp);
                return pg;
            };
            double yEnd;
            AnaDraw(o.Ana, newPage, ph, mg, avail, bottom, accent, shades, out yEnd);
            if (yEnd + 14 + hdrH + 6 * (lh + 2 * pad) <= bottom) {
                st.Page.Append(Rgb(accent)).Append(" rg ").Append(F(mg)).Append(' ').Append(F(ph - yEnd - 2 - 15)).Append(" 3 15 re f\n");
                st.Page.Append("BT /F2 12 Tf ").Append(Rgb("#1F2328")).Append(" rg 1 0 0 1 ").Append(F(mg + 9)).Append(' ').Append(F(ph - yEnd - 13)).Append(" Tm (").Append(PdfStr("Tabela")).Append(") Tj ET\n");
                st.Y = yEnd + 24;
                colHead();
            } else { startPage(); }
        } else { startPage(); }
        int nRows = rows.Count;
        Meas nextM = null;
        for (int ri = 0; ri < nRows; ri++) {
            CerPdfRow r = rows[ri];
            if (r.Band != null) {
                double bh = lh + 2 * pad + 3;
                double need = bh + lh + 2 * pad;                                  // traka ne ostaje sama na dnu strane
                if (ri + 1 < nRows && rows[ri + 1].Band == null) { nextM = measure(rows[ri + 1]); need = bh + 2 + nextM.H; }
                if (st.Y + need > bottom) { startPage(); }
                StringBuilder sbb = st.Page; double yb = st.Y + 2;
                string bc = Has(r.Color) ? r.Color : accent;
                sbb.Append(Tint(bc, 0.14)).Append(" rg ").Append(F(mg)).Append(' ').Append(F(ph - yb - bh + 1)).Append(' ').Append(F(avail)).Append(' ').Append(F(bh - 1)).Append(" re f\n");
                sbb.Append(Rgb(bc)).Append(" rg ").Append(F(mg)).Append(' ').Append(F(ph - yb - bh + 1)).Append(" 3 ").Append(F(bh - 1)).Append(" re f\n");
                sbb.Append("BT /F2 ").Append(F(fs + 0.5)).Append(" Tf ").Append(Rgb("#1F2328")).Append(" rg 1 0 0 1 ").Append(F(mg + 9)).Append(' ').Append(F(ph - yb - pad - fs - 1)).Append(" Tm (").Append(PdfStr(r.Band)).Append(") Tj ET\n");
                st.Y = yb + bh;
                st.Zebra = 0;
                continue;
            }
            Meas mm = nextM != null ? nextM : measure(r); nextM = null;
            string[][] cls = mm.Lines; double rh = mm.H;
            if (st.Y + rh > bottom) { startPage(); }
            StringBuilder sb = st.Page; double yy = st.Y;
            string zbg = o.ZebraBg == null ? "#F7F9FA" : o.ZebraBg;
            if (st.Zebra % 2 == 1 && zbg.Length > 0) { sb.Append(Rgb(zbg)).Append(" rg ").Append(F(mg)).Append(' ').Append(F(ph - yy - rh)).Append(' ').Append(F(avail)).Append(' ').Append(F(rh)).Append(" re f\n"); }
            st.Zebra++;
            for (int c = 0; c < n; c++) {
                if (cols[c].Pic) {
                    string k = Cell(r, c);
                    Img im;
                    if (k.Length > 0 && imgs.TryGetValue(k, out im)) {
                        double sc = Math.Min(picPt / im.W, picPt / im.H);
                        double iw = im.W * sc; double ih = im.H * sc;
                        double ix = xs[c] + (wid[c] - iw) / 2; double iy = yy + (rh - ih) / 2;
                        sb.Append("q ").Append(F(iw)).Append(" 0 0 ").Append(F(ih)).Append(' ').Append(F(ix)).Append(' ').Append(F(ph - iy - ih)).Append(" cm /").Append(im.Name).Append(" Do Q\n");
                    }
                    continue;
                }
                string[] lines = cls[c];
                if (lines == null || lines.Length == 0) { continue; }
                string al = cols[c].Align ?? "";
                double ty0 = yy + (rh - lines.Length * lh) / 2;
                int li = 0;
                string col = (r.Colors != null && c < r.Colors.Length && Has(r.Colors[c])) ? r.Colors[c] : "#1F2328";
                string fnt = (r.Bold != null && c < r.Bold.Length && r.Bold[c]) ? "/F2" : "/F1";
                string rgb = Rgb(col);
                foreach (string t in lines) {
                    double tw = TextW(t, false, fs);
                    double tx = string.Equals(al, "R", StringComparison.OrdinalIgnoreCase) ? xs[c + 1] - pad - tw
                              : string.Equals(al, "C", StringComparison.OrdinalIgnoreCase) ? xs[c] + (wid[c] - tw) / 2 : xs[c] + pad;
                    sb.Append("BT ").Append(fnt).Append(' ').Append(F(fs)).Append(" Tf ").Append(rgb).Append(" rg 1 0 0 1 ").Append(F(tx)).Append(' ').Append(F(ph - ty0 - li * lh - fs * 0.9)).Append(" Tm (").Append(PdfStr(t)).Append(") Tj ET\n");
                    li++;
                }
            }
            if (o.Grid < 0) { sb.Append(Rgb("#E3E7EB")).Append(" RG 0.4 w ").Append(F(mg)).Append(' ').Append(F(ph - yy - rh)).Append(" m ").Append(F(mg + avail)).Append(' ').Append(F(ph - yy - rh)).Append(" l S\n"); }
            else if (o.Grid > 0) {
                sb.Append(Rgb(Has(o.GridColor) ? o.GridColor : "#D3D8DE")).Append(" RG 0.5 w ").Append(F(mg)).Append(' ').Append(F(ph - yy - rh)).Append(" m ").Append(F(mg + avail)).Append(' ').Append(F(ph - yy - rh)).Append(" l ");
                if (o.Grid == 2) { for (int c = 0; c <= n; c++) { sb.Append(F(xs[c])).Append(' ').Append(F(ph - yy)).Append(" m ").Append(F(xs[c])).Append(' ').Append(F(ph - yy - rh)).Append(" l "); } }
                sb.Append("S\n");
            }
            st.Y = yy + rh;
        }
        if (nRows == 0) {
            st.Page.Append("BT /F1 9 Tf ").Append(Rgb("#5F6B76")).Append(" rg 1 0 0 1 ").Append(F(mg)).Append(' ').Append(F(ph - st.Y - 16)).Append(" Tm (").Append(PdfStr("Nema redova.")).Append(") Tj ET\n");
        }
        // podnozje: tekst lijevo, Strana i / n desno
        int np = st.Pages.Count;
        for (int i = 0; i < np; i++) {
            StringBuilder sbp = st.Pages[i];
            double fy = mg - 4;
            if (Has(o.MarkPath) && Has(o.MarkColor) && o.MarkWater) {
                // 1.33.0: vodeni zig sektora (preko sadrzaja, jedva vidljiv - /GW)
                double ws = Math.Min(260, avail * 0.42);
                sbp.Append("q /GW gs\n").Append(CerIcon.Pdf(o.MarkPath, pw - mg - ws - 6, ph - mg - 22 - ws, ws, ph, Rgb(o.MarkColor), 1.4)).Append("Q\n");
            }
            sbp.Append(Rgb("#D5DBE0")).Append(" RG 0.5 w ").Append(F(mg)).Append(' ').Append(F(fy + 9)).Append(" m ").Append(F(mg + avail)).Append(' ').Append(F(fy + 9)).Append(" l S\n");
            if (Has(o.Footer)) { sbp.Append("BT /F1 7 Tf ").Append(Rgb("#7A8590")).Append(" rg 1 0 0 1 ").Append(F(mg)).Append(' ').Append(F(fy)).Append(" Tm (").Append(PdfStr(o.Footer)).Append(") Tj ET\n"); }
            string pt = "Strana " + (i + 1).ToString(Inv) + " / " + np.ToString(Inv);
            double ptw = TextW(pt, false, 7);
            sbp.Append("BT /F1 7 Tf ").Append(Rgb("#7A8590")).Append(" rg 1 0 0 1 ").Append(F(pw - mg - ptw)).Append(' ').Append(F(fy)).Append(" Tm (").Append(PdfStr(pt)).Append(") Tj ET\n");
        }
        // fajl: objekti 1 katalog, 2 strane, 3-4 fontovi, 5 info, slike, pa za svaku stranu sadrzaj + strana
        Encoding lat = Encoding.GetEncoding(28591);
        using (MemoryStream ms = new MemoryStream()) {
            List<long> offs = new List<long>();
            Action<string> wr = delegate(string s) { byte[] bb = lat.GetBytes(s); ms.Write(bb, 0, bb.Length); };
            Action<int, string> obj = delegate(int id, string body) {
                while (offs.Count < id) { offs.Add(0); }
                offs[id - 1] = ms.Position; wr(id.ToString(Inv) + " 0 obj\n" + body + "\nendobj\n");
            };
            Action<int, string, byte[]> objStream = delegate(int id, string dict, byte[] data) {
                while (offs.Count < id) { offs.Add(0); }
                offs[id - 1] = ms.Position;
                wr(id.ToString(Inv) + " 0 obj\n<< " + dict + " /Length " + data.Length.ToString(Inv) + " >>\nstream\n");
                ms.Write(data, 0, data.Length);
                wr("\nendstream\nendobj\n");
            };
            wr("%PDF-1.4\n%"); ms.Write(new byte[] { 0xE2, 0xE3, 0xCF, 0xD3 }, 0, 4); wr("\n");
            int nextId = 6;
            foreach (string key in imgOrder) { imgs[key].Obj = nextId; nextId++; }
            int shId = nextId; nextId += shades.Count;
            StringBuilder kids = new StringBuilder();
            for (int i = 0; i < np; i++) { if (i > 0) { kids.Append(' '); } kids.Append((nextId + 2 * i + 1).ToString(Inv)).Append(" 0 R"); }
            obj(1, "<< /Type /Catalog /Pages 2 0 R >>");
            obj(2, "<< /Type /Pages /Kids [" + kids.ToString() + "] /Count " + np.ToString(Inv) + " >>");
            obj(3, "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding << /Type /Encoding /BaseEncoding /WinAnsiEncoding " + EncDiff + " >> >>");
            obj(4, "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica-Bold /Encoding << /Type /Encoding /BaseEncoding /WinAnsiEncoding " + EncDiff + " >> >>");
            string created = Has(o.Created) ? o.Created : DateTime.Now.ToString("yyyyMMddHHmmss", Inv);
            obj(5, "<< /Title " + HexU(title) + " /Producer " + HexU("Cer IT - Posalji-Izvjestaje.ps1") + " /CreationDate (D:" + created + ") >>");
            foreach (string key in imgOrder) {
                Img im = imgs[key];
                string cs = im.C == 1 ? "/DeviceGray" : (im.C == 4 ? "/DeviceCMYK /Decode [1 0 1 0 1 0 1 0]" : "/DeviceRGB");
                objStream(im.Obj, "/Type /XObject /Subtype /Image /Width " + im.W.ToString(Inv) + " /Height " + im.H.ToString(Inv) + " /ColorSpace " + cs + " /BitsPerComponent 8 /Filter /DCTDecode", im.Bytes);
            }
            for (int i = 0; i < shades.Count; i++) {
                obj(shId + i, "<< /ShadingType 2 /ColorSpace /DeviceRGB /Coords [0 1 1 0] /Function << /FunctionType 2 /Domain [0 1] /C0 [" + Rgb(shades[i][0]) + "] /C1 [" + Rgb(shades[i][1]) + "] /N 1 >> /Extend [true true] >>");
            }
            string xo = "";
            if (shades.Count > 0) {
                StringBuilder sh = new StringBuilder(" /Shading << ");
                for (int i = 0; i < shades.Count; i++) { if (i > 0) { sh.Append(' '); } sh.Append("/Sh").Append(i.ToString(Inv)).Append(' ').Append((shId + i).ToString(Inv)).Append(" 0 R"); }
                xo = sh.Append(" >>").ToString();
            }
            // 1.33.0: providnost za znak sektora (GW vodeni zig strane, GC / GD znak na kartici u boji / na bijeloj)
            if ((Has(o.MarkPath) && Has(o.MarkColor)) || (o.Ana != null && Has(o.Ana.MarkPath) && Has(o.Ana.MarkColor))) {
                xo += " /ExtGState << /GW << /Type /ExtGState /CA 0.07 /ca 0.07 >> /GC << /Type /ExtGState /CA 0.24 /ca 0.24 >> /GD << /Type /ExtGState /CA 0.12 /ca 0.12 >> >>";
            }
            if (imgOrder.Count > 0) {
                StringBuilder x = new StringBuilder(" /XObject << ");
                for (int i = 0; i < imgOrder.Count; i++) { Img im = imgs[imgOrder[i]]; if (i > 0) { x.Append(' '); } x.Append('/').Append(im.Name).Append(' ').Append(im.Obj.ToString(Inv)).Append(" 0 R"); }
                x.Append(" >>"); xo += x.ToString();
            }
            for (int i = 0; i < np; i++) {
                int cid = nextId + 2 * i;
                byte[] raw = lat.GetBytes(st.Pages[i].ToString());
                objStream(cid, "/Filter /FlateDecode", Zlib(raw));
                obj(cid + 1, "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 " + F(pw) + " " + F(ph) + "] /Resources << /Font << /F1 3 0 R /F2 4 0 R >>" + xo + " >> /Contents " + cid.ToString(Inv) + " 0 R >>");
            }
            long xref = ms.Position;
            int cnt = offs.Count + 1;
            wr("xref\n0 " + cnt.ToString(Inv) + "\n0000000000 65535 f \n");
            foreach (long of in offs) { wr(of.ToString("0000000000", Inv) + " 00000 n \n"); }
            wr("trailer\n<< /Size " + cnt.ToString(Inv) + " /Root 1 0 R /Info 5 0 R >>\nstartxref\n" + xref.ToString(Inv) + "\n%%EOF\n");
            File.WriteAllBytes(path, ms.ToArray());
        }
        return np;
    }
    // ---------- 1.31.0: strana Analitika (kartice i grafikoni) ----------
    // y se racuna odozgo (kao u tabeli); PDF y = ph - y
    static void Txt(StringBuilder sb, double ph, bool bold, double size, string color, double x, double yBase, string s) {
        if (string.IsNullOrEmpty(s)) { return; }
        sb.Append("BT ").Append(bold ? "/F2 " : "/F1 ").Append(F(size)).Append(" Tf ").Append(Rgb(color)).Append(" rg 1 0 0 1 ").Append(F(x)).Append(' ').Append(F(ph - yBase)).Append(" Tm (").Append(PdfStr(s)).Append(") Tj ET\n");
    }
    // tekst skracen na sirinu w (sa ...)
    static string Fit(string s, bool bold, double size, double w) {
        if (string.IsNullOrEmpty(s) || TextW(s, bold, size) <= w) { return s ?? ""; }
        string t = s;
        while (t.Length > 1 && TextW(t + "\u2026", bold, size) > w) { t = t.Substring(0, t.Length - 1); }
        return t.TrimEnd() + "\u2026";
    }
    // zaobljen pravougaonik (putanja bez bojenja); x, yTop odozgo
    static string RRect(double x, double yTop, double w, double h, double r, double ph) {
        r = Math.Max(0.0, Math.Min(r, Math.Min(w, h) / 2));
        double x0 = x, x1 = x + w, y1 = ph - yTop, y0 = ph - yTop - h, k = 0.5523 * r;
        StringBuilder p = new StringBuilder();
        p.Append(F(x0 + r)).Append(' ').Append(F(y0)).Append(" m ").Append(F(x1 - r)).Append(' ').Append(F(y0)).Append(" l ");
        p.Append(F(x1 - r + k)).Append(' ').Append(F(y0)).Append(' ').Append(F(x1)).Append(' ').Append(F(y0 + r - k)).Append(' ').Append(F(x1)).Append(' ').Append(F(y0 + r)).Append(" c ");
        p.Append(F(x1)).Append(' ').Append(F(y1 - r)).Append(" l ");
        p.Append(F(x1)).Append(' ').Append(F(y1 - r + k)).Append(' ').Append(F(x1 - r + k)).Append(' ').Append(F(y1)).Append(' ').Append(F(x1 - r)).Append(' ').Append(F(y1)).Append(" c ");
        p.Append(F(x0 + r)).Append(' ').Append(F(y1)).Append(" l ");
        p.Append(F(x0 + r - k)).Append(' ').Append(F(y1)).Append(' ').Append(F(x0)).Append(' ').Append(F(y1 - r + k)).Append(' ').Append(F(x0)).Append(' ').Append(F(y1 - r)).Append(" c ");
        p.Append(F(x0)).Append(' ').Append(F(y0 + r)).Append(" l ");
        p.Append(F(x0)).Append(' ').Append(F(y0 + r - k)).Append(' ').Append(F(x0 + r - k)).Append(' ').Append(F(y0)).Append(' ').Append(F(x0 + r)).Append(' ').Append(F(y0)).Append(" c h ");
        return p.ToString();
    }
    // luk kruga od ugla a0 do a1 (radijani, PDF koordinate, centar cx, cy) kao Bezier segmenti do 90 stepeni; bez pocetnog m
    static void Arc(StringBuilder sb, double cx, double cy, double r, double a0, double a1) {
        int segs = Math.Max(1, (int)Math.Ceiling(Math.Abs(a1 - a0) / (Math.PI / 2) - 1e-9));
        double d = (a1 - a0) / segs;
        for (int i = 0; i < segs; i++) {
            double ta = a0 + i * d, tb = ta + d, k = 4.0 / 3.0 * Math.Tan(d / 4);
            double c1x = cx + r * (Math.Cos(ta) - k * Math.Sin(ta)), c1y = cy + r * (Math.Sin(ta) + k * Math.Cos(ta));
            double c2x = cx + r * (Math.Cos(tb) + k * Math.Sin(tb)), c2y = cy + r * (Math.Sin(tb) - k * Math.Cos(tb));
            sb.Append(F(c1x)).Append(' ').Append(F(c1y)).Append(' ').Append(F(c2x)).Append(' ').Append(F(c2y)).Append(' ')
              .Append(F(cx + r * Math.Cos(tb))).Append(' ').Append(F(cy + r * Math.Sin(tb))).Append(" c ");
        }
    }
    static string Col(CerPdfAna a, int i, string accent) {
        if (a.Colors != null && a.Colors.Length > 0) { string c = a.Colors[i % a.Colors.Length]; if (Has(c)) { return c.StartsWith("#") ? c : "#" + c; } }
        return accent;
    }
    // krug (cetiri Bezierove krive) kao PDF putanja; y odozgo
    static string Circle(double cx, double cy, double r, double ph) {
        double k = 0.5523 * r, Y = ph - cy;
        return F(cx + r) + " " + F(Y) + " m " + F(cx + r) + " " + F(Y + k) + " " + F(cx + k) + " " + F(Y + r) + " " + F(cx) + " " + F(Y + r) + " c " +
               F(cx - k) + " " + F(Y + r) + " " + F(cx - r) + " " + F(Y + k) + " " + F(cx - r) + " " + F(Y) + " c " +
               F(cx - r) + " " + F(Y - k) + " " + F(cx - k) + " " + F(Y - r) + " " + F(cx) + " " + F(Y - r) + " c " +
               F(cx + k) + " " + F(Y - r) + " " + F(cx + r) + " " + F(Y - k) + " " + F(cx + r) + " " + F(Y) + " c ";
    }
    // 1.33.0: znak sektora u krugu (x, y gore lijevo, precnik dia); bg = boja kruga, fg = boja linija
    static void Badge(StringBuilder sb, string path, double x, double y, double dia, double ph, string bg, string fg, double stroke) {
        sb.Append(Rgb(bg)).Append(" rg ").Append(Circle(x + dia / 2, y + dia / 2, dia / 2, ph)).Append("f\n");
        double isz = dia * 0.6;
        sb.Append(CerIcon.Pdf(path, x + (dia - isz) / 2, y + (dia - isz) / 2, isz, ph, Rgb(fg), stroke));
    }
    // podrazumijevana paleta (Cerovo narandzasta, kao 1.31.0): Base, Deep, OnLbl, OnSub, OnBadge, Light, Dark, Line, Mark, MarkOff, Text, Border, Mid
    static readonly string[] DefPal = { "#F7931D", "#D4570A", "#FFF4E6", "#FFE9CF", "#C25A07", "#FFF3E6", "#B35C00", "#F2DCC4", "#FFE3C2", "#E9B985", "#B35C00", "#E6DFD7", "#E8740F" };
    static string[] PalOf(string[] p) { return (p != null && p.Length >= 13) ? p : null; }
    // prelaz (od, do) -> indeks /ShN (isti prelaz se koristi vise puta)
    static int ShadeId(List<string[]> shades, string a, string b) {
        for (int i = 0; i < shades.Count; i++) { if (shades[i][0] == a && shades[i][1] == b) { return i; } }
        shades.Add(new string[] { a, b });
        return shades.Count - 1;
    }
    static void ShadeFill(StringBuilder sb, string path, int si, double x, double yTop, double w, double h, double ph) {
        sb.Append("q ").Append(path).Append("W n ").Append(F(w)).Append(" 0 0 ").Append(F(h)).Append(' ').Append(F(x)).Append(' ').Append(F(ph - yTop - h))
          .Append(" cm /Sh").Append(si.ToString(Inv)).Append(" sh Q\n");
    }
    // 1.32.0: traka ispod naslova prve strane (zarada): kartica sa paletom u boji (prelaz), ostale svijetle. Vraca y ispod trake.
    static double StripDraw(StringBuilder sb, CerPdfKpi[] ks, double ph, double mg, double avail, double y, List<string[]> shades) {
        int n = 0; foreach (CerPdfKpi k in ks) { if (k != null) { n++; } }
        if (n == 0) { return y - 9; }
        double gap = 7, h = 31, w = Math.Min(176, (avail - gap * (n - 1)) / n);
        int c = 0;
        foreach (CerPdfKpi k in ks) {
            if (k == null) { continue; }
            double x = mg + c * (w + gap);
            string[] pal = PalOf(k.Pal);
            string path = RRect(x, y, w, h, 6, ph);
            string lc = "#6B7785", vc = "#1F2328", bbg = "#EEF1F4", bfg = "#33393F", sc = "#8A949E";
            if (pal != null) {
                ShadeFill(sb, path, ShadeId(shades, pal[0], pal[1]), x, y, w, h, ph);
                lc = pal[2]; vc = "#FFFFFF"; bbg = "#FFFFFF"; bfg = pal[4]; sc = pal[3];
            } else {
                sb.Append(Rgb("#F7F8FA")).Append(" rg ").Append(Rgb("#E3E7EB")).Append(" RG 0.7 w ").Append(path).Append("B\n");
            }
            Txt(sb, ph, true, 6.4, lc, x + 8, y + 10.5, Fit(k.Label ?? "", true, 6.4, w - 16));
            double vs = 11.5;
            string v = k.Value ?? "";
            double bw = Has(k.Badge) ? TextW(k.Badge, true, 6.2) + 8 : 0;
            double sw = Has(k.Badge) && Has(k.Sub) ? Math.Min(TextW(k.Sub, false, 6.2), 60) + 4 : 0;
            while (vs > 7.5 && TextW(v, true, vs) + (bw > 0 ? bw + 6 + sw : 0) > w - 16) { vs -= 0.5; }
            Txt(sb, ph, true, vs, vc, x + 8, y + 25, v);
            if (bw > 0) {
                double bx = x + 8 + TextW(v, true, vs) + 6;
                sb.Append(Rgb(bbg)).Append(" rg ").Append(RRect(bx, y + 17.6, bw, 9.4, 4.7, ph)).Append("f\n");
                Txt(sb, ph, true, 6.2, bfg, bx + 4, y + 24.4, k.Badge);
                if (sw > 0) { Txt(sb, ph, false, 6.2, sc, bx + bw + 4, y + 24.4, Fit(k.Sub, false, 6.2, x + w - 6 - (bx + bw + 4))); }
            }
            c++;
        }
        return y + h;
    }
    // Analitika: naslov, kartice (prva istaknuta; kartica sa paletom - Zarada - svojom bojom), grafikoni po dva u redu; nove strane po potrebi.
    static void AnaDraw(CerPdfAna a, Func<Pg> newPage, double ph, double mg, double avail, double bottom, string accent, List<string[]> shades, out double yEnd) {
        Pg p = newPage();
        StringBuilder sb = p.Sb; double y = p.Y + 2;
        string head = Has(a.Bar) ? a.Bar : accent;
        sb.Append(Rgb(head)).Append(" rg ").Append(F(mg)).Append(' ').Append(F(ph - y - 15)).Append(" 3 15 re f\n");
        Txt(sb, ph, true, 12, "#1F2328", mg + 9, y + 11, "Analitika");
        bool am = Has(a.MarkPath) && Has(a.MarkColor) && a.MarkStyle != "BEZ";
        double pillW = 0;
        if (am && Has(a.MarkName)) {
            // 1.33.0: znak i naziv sektora desno u naslovu Analitike
            pillW = TextW(a.MarkName, true, 7.5) + 30;
            double px0 = mg + avail - pillW;
            sb.Append(Rgb("#FFFFFF")).Append(" rg ").Append(Rgb(a.MarkColor)).Append(" RG 0.8 w ").Append(RRect(px0, y - 1, pillW, 17, 8.5, ph)).Append("B\n");
            Badge(sb, a.MarkPath, px0 + 2.5, y + 1.5, 12, ph, a.MarkColor, "#FFFFFF", 2.3);
            Txt(sb, ph, true, 7.5, a.MarkColor, px0 + 19, y + 10.6, a.MarkName);
        }
        if (Has(a.Sub)) {
            double sx = mg + 9 + TextW("Analitika", true, 12) + 10;
            Txt(sb, ph, false, 8, "#6B7785", sx, y + 11, Fit(a.Sub, false, 8, mg + avail - sx - (pillW > 0 ? pillW + 8 : 0)));
        }
        y += 26;
        // kartice
        CerPdfKpi[] ks = a.Kpis ?? new CerPdfKpi[0];
        string[] tp = PalOf(a.Pal) ?? DefPal;
        string style = Has(a.Style) ? a.Style.ToUpperInvariant() : "ISTAKNUTA";
        double rad = a.Radius > 0 ? Math.Max(2.0, Math.Min(12.0, a.Radius * 0.57)) : 8;
        int per = avail > 700 ? 5 : 4;
        double gap = 8, cw = (avail - gap * (per - 1)) / per;
        bool anyBadge = false; foreach (CerPdfKpi k in ks) { if (k != null && Has(k.Badge)) { anyBadge = true; } }
        double chh = anyBadge ? 66 : 54;
        for (int i = 0; i < ks.Length; i++) {
            CerPdfKpi k = ks[i];
            if (k == null) { continue; }
            int c = i % per;
            if (c == 0 && i > 0) { y += chh + gap; }
            if (c == 0 && y + chh > bottom) { p = newPage(); sb = p.Sb; y = p.Y + 4; }
            double x = mg + c * (cw + gap);
            string[] own = PalOf(k.Pal);
            bool prof = own != null;
            string[] pal = own ?? tp;
            bool filled = style != "MINIMAL" && (i == 0 || prof || style == "SVE");
            string path = RRect(x, y, cw, chh, rad, ph);
            string lc, vc, sc, bbg, bfg, mk;
            if (filled) {
                ShadeFill(sb, path, ShadeId(shades, pal[0], pal[1]), x, y, cw, chh, ph);
                lc = pal[2]; vc = "#FFFFFF"; sc = pal[3]; bbg = "#FFFFFF"; bfg = pal[4]; mk = pal[8];
            } else {
                string bg = "#FFFFFF", bd = tp[11], bar = null; bool top = false;
                if (style == "MINIMAL") { if (prof) { bg = pal[5]; bd = pal[7]; } bar = (i == 0 || prof) ? pal[12] : tp[7]; }
                else if (style == "TONIRANE") { bg = tp[5]; bd = tp[7]; bar = tp[0]; top = true; }
                sb.Append(Rgb(bg)).Append(" rg ").Append(Rgb(bd)).Append(" RG 0.8 w ").Append(path).Append("B\n");
                if (bar != null) {
                    // traka u boji (gore / lijevo), odsjecena zaobljenim okvirom
                    sb.Append("q ").Append(path).Append("W n ").Append(Rgb(bar)).Append(" rg ");
                    if (top) { sb.Append(F(x)).Append(' ').Append(F(ph - y - 2.4)).Append(' ').Append(F(cw)).Append(" 2.4 re f Q\n"); }
                    else { sb.Append(F(x)).Append(' ').Append(F(ph - y - chh)).Append(" 2.8 ").Append(F(chh)).Append(" re f Q\n"); }
                }
                lc = "#6B7785"; sc = "#8A949E"; bfg = pal[6]; mk = pal[9];
                vc = (style == "MINIMAL" && (i == 0 || prof)) ? pal[10] : "#1F2328";
                bbg = (style == "TONIRANE" || (style == "MINIMAL" && prof)) ? "#FFFFFF" : pal[5];
            }
            // 1.33.0: znak sektora na kartici (BEDZ u uglu umjesto natpisa, VODENI dolje desno, UZ_NAZIV ispred naziva)
            string ms = am ? (a.MarkStyle ?? "BEDZ") : "";
            if (ms == "VODENI") {
                double ws = chh * 0.95;
                sb.Append("q ").Append(path).Append("W n ").Append(filled ? "/GC gs\n" : "/GD gs\n")
                  .Append(CerIcon.Pdf(a.MarkPath, x + cw - ws * 0.78, y + chh - ws * 0.8, ws, ph, Rgb(filled ? "#FFFFFF" : a.MarkColor), 1.7)).Append("Q\n");
            }
            // natpis CEROVO u uglu (razmak slova)
            double mw = 0;
            if (ms == "BEDZ") {
                mw = 15;
                Badge(sb, a.MarkPath, x + cw - 8 - mw, y + 5, mw, ph, filled ? "#FFFFFF" : a.MarkColor, filled ? a.MarkColor : "#FFFFFF", 2.3);
            } else if (!a.NoMark) {
                mw = TextW("CEROVO", true, 5.2) + 0.9 * 5;
                sb.Append("BT /F2 5.2 Tf 0.9 Tc ").Append(Rgb(mk)).Append(" rg 1 0 0 1 ").Append(F(x + cw - 8 - mw)).Append(' ').Append(F(ph - y - 12)).Append(" Tm (CEROVO) Tj 0 Tc ET\n");
            }
            double lx = x + 9;
            if (ms == "UZ_NAZIV") { sb.Append(CerIcon.Pdf(a.MarkPath, x + 9, y + 6.6, 8.4, ph, Rgb(filled ? "#FFFFFF" : a.MarkColor), 2.2)); lx = x + 20; }
            string[] ll = SplitLines(k.Label ?? "", true, 7, cw - 16 - (lx - x - 9) - (mw > 0 ? mw + 6 : 0), 2);
            for (int li = 0; li < ll.Length; li++) { Txt(sb, ph, true, 7, lc, li == 0 ? lx : x + 9, y + 13 + li * 8.6, ll[li]); }
            double vs = 15;
            while (vs > 8.5 && TextW(k.Value ?? "", true, vs) > cw - 18) { vs -= 0.5; }
            Txt(sb, ph, true, vs, vc, x + 9, y + 39, k.Value ?? "");
            if (Has(k.Badge)) {
                double bw = TextW(k.Badge, true, 6.3) + 8;
                sb.Append(Rgb(bbg)).Append(" rg ").Append(RRect(x + 9, y + chh - 17, bw, 9.5, 4.75, ph)).Append("f\n");
                Txt(sb, ph, true, 6.3, bfg, x + 13, y + chh - 10.3, k.Badge);
                Txt(sb, ph, false, 6.3, sc, x + 9 + bw + 4, y + chh - 10.3, Fit(k.Sub, false, 6.3, cw - bw - 24));
            }
        }
        if (ks.Length > 0) { y += chh + 14; }
        // grafikoni: dva u redu
        CerPdfChart[] chs = a.Charts ?? new CerPdfChart[0];
        double gw = (avail - 12) / 2, gh = 172;
        int ci = 0;
        foreach (CerPdfChart ch in chs) {
            if (ch == null || ch.Vals == null || ch.Vals.Length == 0) { continue; }
            int c = ci % 2;
            if (c == 0 && ci > 0) { y += gh + 10; }
            if (c == 0 && y + gh > bottom) { p = newPage(); sb = p.Sb; y = p.Y + 4; }
            string bc = ch.Profit ? (Has(a.ProfitBar) ? a.ProfitBar : "#14A06F") : head;
            Chart(sb, ch, a, mg + c * (gw + 12), y, gw, gh, ph, bc);
            ci++;
        }
        if (ci > 0) { y += gh + 14; }
        yEnd = y;
    }
    static void Chart(StringBuilder sb, CerPdfChart ch, CerPdfAna a, double x, double y, double w, double h, double ph, string accent) {
        sb.Append("1 1 1 rg ").Append(Rgb("#E3E7EB")).Append(" RG 0.7 w ").Append(RRect(x, y, w, h, 6, ph)).Append("B\n");
        Txt(sb, ph, true, 8.2, "#33393F", x + 10, y + 15, Fit(ch.Title ?? "", true, 8.2, w - 20));
        double ix = x + 10, iy = y + 24, iw = w - 20, ih = h - 32;
        int n = ch.Vals.Length;
        string[] cats = ch.Cats ?? new string[0];
        string[] lbl = ch.Labels ?? new string[0];
        Func<int, string> cat = delegate(int i) { return i < cats.Length ? (cats[i] ?? "") : ""; };
        Func<int, string> lab = delegate(int i) { return i < lbl.Length ? (lbl[i] ?? "") : ch.Vals[i].ToString("0.##", Inv); };
        double max = 0, sum = 0;
        for (int i = 0; i < n; i++) { max = Math.Max(max, ch.Vals[i]); sum += Math.Max(0, ch.Vals[i]); }
        string t = (ch.Type ?? "bar").ToLowerInvariant();
        if (t == "pie" || t == "doughnut") {
            if (sum <= 0) { return; }
            double r = Math.Min(ih / 2 - 2, iw * 0.21);
            double cx = ix + r + 4, cy = ph - (iy + ih / 2);
            double ang = Math.PI / 2;
            for (int i = 0; i < n; i++) {
                double v = Math.Max(0, ch.Vals[i]);
                if (v <= 0) { continue; }
                double d = -2 * Math.PI * v / sum;
                sb.Append(Rgb(Col(a, i, accent))).Append(" rg ");
                if (Math.Abs(d) >= 2 * Math.PI - 1e-6) {
                    sb.Append(F(cx + r)).Append(' ').Append(F(cy)).Append(" m "); Arc(sb, cx, cy, r, 0, 2 * Math.PI); sb.Append("h f\n");
                } else {
                    sb.Append(F(cx)).Append(' ').Append(F(cy)).Append(" m ").Append(F(cx + r * Math.Cos(ang))).Append(' ').Append(F(cy + r * Math.Sin(ang))).Append(" l ");
                    Arc(sb, cx, cy, r, ang, ang + d); sb.Append("h f\n");
                }
                ang += d;
            }
            // tanke bijele linije izmedju dijelova
            if (n > 1) {
                sb.Append("1 1 1 RG 0.8 w ");
                ang = Math.PI / 2;
                for (int i = 0; i < n; i++) {
                    double v = Math.Max(0, ch.Vals[i]); if (v <= 0) { continue; }
                    sb.Append(F(cx)).Append(' ').Append(F(cy)).Append(" m ").Append(F(cx + r * Math.Cos(ang))).Append(' ').Append(F(cy + r * Math.Sin(ang))).Append(" l S ");
                    ang += -2 * Math.PI * v / sum;
                }
                sb.Append('\n');
            }
            if (t == "doughnut" || t == "pie") {
                double hr = t == "doughnut" ? r * 0.58 : r * 0.42;
                sb.Append("1 1 1 rg ").Append(F(cx + hr)).Append(' ').Append(F(cy)).Append(" m "); Arc(sb, cx, cy, hr, 0, 2 * Math.PI); sb.Append("h f\n");
            }
            // legenda
            double lx = ix + 2 * r + 18, lw = ix + iw - lx;
            double rowh = Math.Min(13, ih / Math.Max(1, n));
            double ly = iy + (ih - rowh * n) / 2;
            for (int i = 0; i < n; i++) {
                double yy = ly + i * rowh;
                sb.Append(Rgb(Col(a, i, accent))).Append(" rg ").Append(RRect(lx, yy + rowh / 2 - 3.2, 6.4, 6.4, 1.6, ph)).Append("f\n");
                string pl = lab(i);
                double pw2 = TextW(pl, true, 7);
                Txt(sb, ph, true, 7, "#1F2328", ix + iw - pw2, yy + rowh / 2 + 2.5, pl);
                Txt(sb, ph, false, 7, "#33393F", lx + 11, yy + rowh / 2 + 2.5, Fit(cat(i), false, 7, lw - 11 - pw2 - 8));
            }
            return;
        }
        if (t == "bar") {
            double rowh = Math.Min(15, ih / Math.Max(1, n));
            double lw = 0, vw = 0;
            for (int i = 0; i < n; i++) { lw = Math.Max(lw, TextW(cat(i), false, 7)); vw = Math.Max(vw, TextW(lab(i), true, 7)); }
            lw = Math.Min(lw, iw * 0.36); vw = Math.Min(vw, iw * 0.24);
            double bx = ix + lw + 8, bw = iw - lw - 8 - vw - 8;
            for (int i = 0; i < n; i++) {
                double yy = iy + i * rowh, mid = yy + rowh / 2;
                Txt(sb, ph, false, 7, "#33393F", ix, mid + 2.5, Fit(cat(i), false, 7, lw));
                sb.Append(Rgb("#EEF1F4")).Append(" rg ").Append(RRect(bx, mid - 3, bw, 6, 3, ph)).Append("f\n");
                double fw = max > 0 ? Math.Max(1.5, bw * Math.Max(0, ch.Vals[i]) / max) : 1.5;
                sb.Append(Rgb(accent)).Append(" rg ").Append(RRect(bx, mid - 3, fw, 6, 3, ph)).Append("f\n");
                string vl = lab(i);
                Txt(sb, ph, true, 7, "#1F2328", ix + iw - TextW(vl, true, 7), mid + 2.5, vl);
            }
            return;
        }
        // col / line: osnova i vrh, oznake ispod (svaka k-ta kad ih je mnogo)
        double py = iy + 8, phh = ih - 24, base0 = py + phh;
        if (max <= 0) { max = 1; }
        sb.Append(Rgb("#D5DBE0")).Append(" RG 0.5 w ").Append(F(ix)).Append(' ').Append(F(ph - base0)).Append(" m ").Append(F(ix + iw)).Append(' ').Append(F(ph - base0)).Append(" l S\n");
        sb.Append(Rgb("#EEF1F4")).Append(" RG 0.5 w ").Append(F(ix)).Append(' ').Append(F(ph - py)).Append(" m ").Append(F(ix + iw)).Append(' ').Append(F(ph - py)).Append(" l S\n");
        double slot = iw / n;
        int every = 1;
        double catW = 0; for (int i = 0; i < n; i++) { catW = Math.Max(catW, TextW(cat(i), false, 6)); }
        while (every < n && catW + 4 > slot * every) { every++; }
        if (t == "line") {
            StringBuilder ln = new StringBuilder(); StringBuilder ar = new StringBuilder();
            for (int i = 0; i < n; i++) {
                double px = ix + slot * (i + 0.5), pyv = base0 - phh * Math.Max(0, ch.Vals[i]) / max;
                ln.Append(F(px)).Append(' ').Append(F(ph - pyv)).Append(i == 0 ? " m " : " l ");
                if (i == 0) { ar.Append(F(px)).Append(' ').Append(F(ph - base0)).Append(" m "); }
                ar.Append(F(px)).Append(' ').Append(F(ph - pyv)).Append(" l ");
                if (i == n - 1) { ar.Append(F(px)).Append(' ').Append(F(ph - base0)).Append(" l h "); }
            }
            sb.Append(Tint(accent, 0.14)).Append(" rg ").Append(ar.ToString()).Append("f\n");
            sb.Append(Rgb(accent)).Append(" RG 1.3 w 1 J 1 j ").Append(ln.ToString()).Append("S 0 J 0 j\n");
            if (n <= 31) {
                for (int i = 0; i < n; i++) {
                    double px = ix + slot * (i + 0.5), pyv = base0 - phh * Math.Max(0, ch.Vals[i]) / max;
                    sb.Append(Rgb(accent)).Append(" rg ").Append(F(px + 1.6)).Append(' ').Append(F(ph - pyv)).Append(" m "); Arc(sb, px, ph - pyv, 1.6, 0, 2 * Math.PI); sb.Append("h f\n");
                }
            }
            // najveca vrijednost (oznaka iznad tacke)
            int im = 0; for (int i = 1; i < n; i++) { if (ch.Vals[i] > ch.Vals[im]) { im = i; } }
            string ml = lab(im); double mlw = TextW(ml, true, 6.3);
            double mx = Math.Max(ix, Math.Min(ix + iw - mlw, ix + slot * (im + 0.5) - mlw / 2));
            Txt(sb, ph, true, 6.3, "#1F2328", mx, base0 - phh * Math.Max(0, ch.Vals[im]) / max - 4, ml);
        } else {
            double bwc = Math.Min(28, slot * 0.62);
            for (int i = 0; i < n; i++) {
                double v = Math.Max(0, ch.Vals[i]), bh = phh * v / max;
                double bx = ix + slot * i + (slot - bwc) / 2;
                if (bh > 0.5) { sb.Append(Rgb(accent)).Append(" rg ").Append(RRect(bx, base0 - bh, bwc, bh, Math.Min(2.5, bh / 2), ph)).Append("f\n"); }
                if (n <= 14) {
                    string vl = lab(i); double vlw = TextW(vl, true, 6);
                    if (vlw <= slot + 6) { Txt(sb, ph, true, 6, "#1F2328", ix + slot * i + (slot - vlw) / 2, base0 - bh - 3, vl); }
                }
            }
        }
        for (int i = 0; i < n; i += every) {
            string cl = Fit(cat(i), false, 6, slot * every - 3);
            double cw = TextW(cl, false, 6);
            double cx = Math.Max(ix, Math.Min(ix + iw - cw, ix + slot * (i + 0.5) - cw / 2));
            Txt(sb, ph, false, 6, "#6B7785", cx, base0 + 9, cl);
        }
    }
    static string HexU(string s) {
        StringBuilder sb = new StringBuilder("<FEFF");
        foreach (byte b in Encoding.BigEndianUnicode.GetBytes(s ?? "")) { sb.Append(b.ToString("X2")); }
        return sb.Append('>').ToString();
    }
}
// 1.33.0 / Cer IT 3.67.0: obiljezja sektora - vektorske ikonice (SVG putanja, 24 x 24) za mejl (PNG sa providnoscu, bez
// System.Drawing: linije se crtaju po udaljenosti od duzi, glatke ivice i okrugli krajevi), PDF (iste linije kao PDF operatori)
// i Excel (PNG). Putanja: M L H V C S Q T A Z (velika = apsolutno, mala = relativno).
public static class CerIcon {
    static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
    // putanja -> potputevi (x0, y0, x1, y1, ...) u jedinicama 24 x 24
    public static List<double[]> Flatten(string d) {
        List<double[]> res = new List<double[]>();
        List<double> cur = null;
        if (string.IsNullOrEmpty(d)) { return res; }
        List<string> tk = new List<string>();
        MatchCollection mc = Regex.Matches(d, @"[MmLlHhVvCcSsQqTtAaZz]|[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?");
        foreach (Match m in mc) { tk.Add(m.Value); }
        int i = 0; char cmd = 'M';
        double x = 0, y = 0, sx = 0, sy = 0, lcx = 0, lcy = 0; char last = ' ';
        while (i < tk.Count) {
            if (char.IsLetter(tk[i][0])) { cmd = tk[i][0]; i++; }
            bool rel = char.IsLower(cmd);
            char up = char.ToUpperInvariant(cmd);
            if (up == 'Z') {
                if (cur != null && cur.Count >= 2) { cur.Add(sx); cur.Add(sy); res.Add(cur.ToArray()); }
                cur = null; x = sx; y = sy; last = 'Z';
                continue;
            }
            int need = up == 'H' || up == 'V' ? 1 : up == 'M' || up == 'L' || up == 'T' ? 2 : up == 'S' || up == 'Q' ? 4 : up == 'C' ? 6 : up == 'A' ? 7 : 0;
            if (need == 0 || i + need > tk.Count) { break; }
            double[] a = new double[need];
            bool bad = false;
            for (int k = 0; k < need; k++) { if (char.IsLetter(tk[i + k][0])) { bad = true; break; } a[k] = double.Parse(tk[i + k], Inv); }
            if (bad) { break; }
            i += need;
            double ox = rel ? x : 0, oy = rel ? y : 0;
            if (up == 'M') {
                if (cur != null && cur.Count >= 4) { res.Add(cur.ToArray()); }
                x = ox + a[0]; y = oy + a[1]; sx = x; sy = y;
                cur = new List<double>(); cur.Add(x); cur.Add(y);
                cmd = rel ? 'l' : 'L';                               // sljedeci parovi su linije
                last = 'M'; continue;
            }
            if (cur == null) { cur = new List<double>(); cur.Add(x); cur.Add(y); sx = x; sy = y; }
            if (up == 'L') { x = ox + a[0]; y = oy + a[1]; cur.Add(x); cur.Add(y); }
            else if (up == 'H') { x = (rel ? x : 0) + a[0]; cur.Add(x); cur.Add(y); }
            else if (up == 'V') { y = (rel ? y : 0) + a[0]; cur.Add(x); cur.Add(y); }
            else if (up == 'C' || up == 'S') {
                double c1x, c1y, c2x, c2y, ex, ey;
                if (up == 'C') { c1x = ox + a[0]; c1y = oy + a[1]; c2x = ox + a[2]; c2y = oy + a[3]; ex = ox + a[4]; ey = oy + a[5]; }
                else {
                    if (last == 'C' || last == 'S') { c1x = 2 * x - lcx; c1y = 2 * y - lcy; } else { c1x = x; c1y = y; }
                    c2x = ox + a[0]; c2y = oy + a[1]; ex = ox + a[2]; ey = oy + a[3];
                }
                Cubic(cur, x, y, c1x, c1y, c2x, c2y, ex, ey);
                lcx = c2x; lcy = c2y; x = ex; y = ey;
            } else if (up == 'Q' || up == 'T') {
                double qx, qy, ex, ey;
                if (up == 'Q') { qx = ox + a[0]; qy = oy + a[1]; ex = ox + a[2]; ey = oy + a[3]; }
                else {
                    if (last == 'Q' || last == 'T') { qx = 2 * x - lcx; qy = 2 * y - lcy; } else { qx = x; qy = y; }
                    ex = ox + a[0]; ey = oy + a[1];
                }
                Cubic(cur, x, y, x + 2.0 / 3 * (qx - x), y + 2.0 / 3 * (qy - y), ex + 2.0 / 3 * (qx - ex), ey + 2.0 / 3 * (qy - ey), ex, ey);
                lcx = qx; lcy = qy; x = ex; y = ey;
            } else if (up == 'A') {
                double ex = ox + a[5], ey = oy + a[6];
                Arc(cur, x, y, a[0], a[1], a[2], a[3] != 0, a[4] != 0, ex, ey);
                x = ex; y = ey;
            }
            last = up;
        }
        if (cur != null && cur.Count >= 4) { res.Add(cur.ToArray()); }
        return res;
    }
    static void Cubic(List<double> c, double x0, double y0, double x1, double y1, double x2, double y2, double x3, double y3) {
        int n = 14;
        for (int k = 1; k <= n; k++) {
            double t = (double)k / n, u = 1 - t;
            c.Add(u * u * u * x0 + 3 * u * u * t * x1 + 3 * u * t * t * x2 + t * t * t * x3);
            c.Add(u * u * u * y0 + 3 * u * u * t * y1 + 3 * u * t * t * y2 + t * t * t * y3);
        }
    }
    // SVG luk (krajnje tacke) -> tacke na elipsi
    static void Arc(List<double> c, double x1, double y1, double rx, double ry, double phiDeg, bool large, bool sweep, double x2, double y2) {
        if (rx == 0 || ry == 0) { c.Add(x2); c.Add(y2); return; }
        rx = Math.Abs(rx); ry = Math.Abs(ry);
        double phi = phiDeg * Math.PI / 180, cp = Math.Cos(phi), sp = Math.Sin(phi);
        double dx = (x1 - x2) / 2, dy = (y1 - y2) / 2;
        double x1p = cp * dx + sp * dy, y1p = -sp * dx + cp * dy;
        double lam = x1p * x1p / (rx * rx) + y1p * y1p / (ry * ry);
        if (lam > 1) { double s = Math.Sqrt(lam); rx *= s; ry *= s; }
        double num = rx * rx * ry * ry - rx * rx * y1p * y1p - ry * ry * x1p * x1p;
        double den = rx * rx * y1p * y1p + ry * ry * x1p * x1p;
        double co = den == 0 ? 0 : Math.Sqrt(Math.Max(0, num / den));
        if (large == sweep) { co = -co; }
        double cxp = co * rx * y1p / ry, cyp = -co * ry * x1p / rx;
        double cx = cp * cxp - sp * cyp + (x1 + x2) / 2, cy = sp * cxp + cp * cyp + (y1 + y2) / 2;
        double th1 = Math.Atan2((y1p - cyp) / ry, (x1p - cxp) / rx);
        double th2 = Math.Atan2((-y1p - cyp) / ry, (-x1p - cxp) / rx);
        double dth = th2 - th1;
        if (sweep && dth < 0) { dth += 2 * Math.PI; }
        if (!sweep && dth > 0) { dth -= 2 * Math.PI; }
        int n = Math.Max(4, (int)Math.Ceiling(Math.Abs(dth) / (Math.PI / 18)));
        for (int k = 1; k <= n; k++) {
            double t = th1 + dth * k / n;
            double px = rx * Math.Cos(t), py = ry * Math.Sin(t);
            c.Add(cp * px - sp * py + cx); c.Add(sp * px + cp * py + cy);
        }
    }
    static void Hex(string h, out int r, out int g, out int b) {
        h = (h ?? "").TrimStart('#');
        if (h.Length == 8) { h = h.Substring(2); }
        if (h.Length != 6) { r = g = b = 0; return; }
        r = Convert.ToInt32(h.Substring(0, 2), 16); g = Convert.ToInt32(h.Substring(2, 2), 16); b = Convert.ToInt32(h.Substring(4, 2), 16);
    }
    // PNG (RGBA, providno): ikonica velicine size * iconFrac na sredini; stroke = debljina linije u jedinicama 24;
    // bg = boja kruga ispod (null = bez kruga), bgAlpha providnost kruga.
    public static byte[] Png(string d, int size, string color, double alpha, double stroke, string bg, double bgAlpha, double iconFrac) {
        int n = Math.Max(4, Math.Min(1024, size));
        double isz = n * iconFrac, ox = (n - isz) / 2, oy = (n - isz) / 2, k = isz / 24.0;
        List<double[]> paths = Flatten(d);
        List<double> seg = new List<double>();
        foreach (double[] p in paths) { for (int i = 0; i + 3 < p.Length; i += 2) { seg.Add(ox + p[i] * k); seg.Add(oy + p[i + 1] * k); seg.Add(ox + p[i + 2] * k); seg.Add(oy + p[i + 3] * k); } }
        double[] s = seg.ToArray();
        double hw = stroke * k / 2;
        int cr, cg, cb, br = 0, bgc = 0, bb = 0;
        Hex(color, out cr, out cg, out cb);
        bool hasBg = !string.IsNullOrEmpty(bg);
        if (hasBg) { Hex(bg, out br, out bgc, out bb); }
        double R = n / 2.0, cx = n / 2.0, cy = n / 2.0;
        byte[] raw = new byte[n * (n * 4 + 1)];
        for (int py = 0; py < n; py++) {
            int row = py * (n * 4 + 1); raw[row] = 0;
            for (int px = 0; px < n; px++) {
                double fx = px + 0.5, fy = py + 0.5;
                double ar = 0, ag = 0, ab = 0, aa = 0;                          // predmnozeno
                if (hasBg) {
                    double dc = Math.Sqrt((fx - cx) * (fx - cx) + (fy - cy) * (fy - cy));
                    double cov = Math.Max(0, Math.Min(1, R - 0.25 - dc + 0.5)) * bgAlpha;
                    ar = br * cov; ag = bgc * cov; ab = bb * cov; aa = cov;
                }
                double md = double.MaxValue;
                for (int j = 0; j < s.Length; j += 4) {
                    double x0 = s[j], y0 = s[j + 1], vx = s[j + 2] - x0, vy = s[j + 3] - y0;
                    double ll = vx * vx + vy * vy, t = 0;
                    if (ll > 0) { t = ((fx - x0) * vx + (fy - y0) * vy) / ll; if (t < 0) { t = 0; } else if (t > 1) { t = 1; } }
                    double qx = x0 + t * vx - fx, qy = y0 + t * vy - fy, dd = qx * qx + qy * qy;
                    if (dd < md) { md = dd; }
                }
                double ic = s.Length == 0 ? 0 : Math.Max(0, Math.Min(1, hw + 0.5 - Math.Sqrt(md))) * alpha;
                ar = cr * ic + ar * (1 - ic); ag = cg * ic + ag * (1 - ic); ab = cb * ic + ab * (1 - ic); aa = ic + aa * (1 - ic);
                int o = row + 1 + px * 4;
                if (aa > 0) { raw[o] = (byte)Math.Round(ar / aa); raw[o + 1] = (byte)Math.Round(ag / aa); raw[o + 2] = (byte)Math.Round(ab / aa); }
                raw[o + 3] = (byte)Math.Round(aa * 255);
            }
        }
        return Encode(n, n, raw);
    }
    static readonly uint[] CrcT = MakeCrc();
    static uint[] MakeCrc() {
        uint[] t = new uint[256];
        for (uint n = 0; n < 256; n++) { uint c = n; for (int k = 0; k < 8; k++) { c = (c & 1) != 0 ? 0xEDB88320u ^ (c >> 1) : c >> 1; } t[n] = c; }
        return t;
    }
    static void Chunk(Stream o, string type, byte[] data) {
        byte[] len = BitConverter.GetBytes(data.Length); Array.Reverse(len); o.Write(len, 0, 4);
        byte[] tb = Encoding.ASCII.GetBytes(type); o.Write(tb, 0, 4); o.Write(data, 0, data.Length);
        uint c = 0xFFFFFFFFu;
        foreach (byte b in tb) { c = CrcT[(c ^ b) & 0xFF] ^ (c >> 8); }
        foreach (byte b in data) { c = CrcT[(c ^ b) & 0xFF] ^ (c >> 8); }
        byte[] cb = BitConverter.GetBytes(c ^ 0xFFFFFFFFu); Array.Reverse(cb); o.Write(cb, 0, 4);
    }
    static byte[] Encode(int w, int h, byte[] raw) {
        MemoryStream o = new MemoryStream();
        o.Write(new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A }, 0, 8);
        byte[] ih = new byte[13];
        byte[] wb = BitConverter.GetBytes(w); Array.Reverse(wb); Array.Copy(wb, 0, ih, 0, 4);
        byte[] hb = BitConverter.GetBytes(h); Array.Reverse(hb); Array.Copy(hb, 0, ih, 4, 4);
        ih[8] = 8; ih[9] = 6; ih[10] = 0; ih[11] = 0; ih[12] = 0;
        Chunk(o, "IHDR", ih);
        MemoryStream z = new MemoryStream();
        z.WriteByte(0x78); z.WriteByte(0x9C);
        using (DeflateStream ds = new DeflateStream(z, CompressionMode.Compress, true)) { ds.Write(raw, 0, raw.Length); }
        uint a = 1, b2 = 0;
        foreach (byte v in raw) { a = (a + v) % 65521; b2 = (b2 + a) % 65521; }
        uint ad = (b2 << 16) | a;
        byte[] adb = BitConverter.GetBytes(ad); Array.Reverse(adb); z.Write(adb, 0, 4);
        Chunk(o, "IDAT", z.ToArray());
        Chunk(o, "IEND", new byte[0]);
        return o.ToArray();
    }
    // PDF operatori: ikonica u kvadratu (x, y) gore lijevo, stranica size (tacke), visina strane ph; linija u boji (r g b), okrugli krajevi
    public static string Pdf(string d, double x, double y, double size, double ph, string rgb, double stroke) {
        StringBuilder sb = new StringBuilder();
        double k = size / 24.0;
        sb.Append("q ").Append(rgb).Append(" RG ").Append((stroke * k).ToString("0.###", Inv)).Append(" w 1 J 1 j\n");
        foreach (double[] p in Flatten(d)) {
            for (int i = 0; i + 1 < p.Length; i += 2) {
                sb.Append((x + p[i] * k).ToString("0.###", Inv)).Append(' ').Append((ph - y - p[i + 1] * k).ToString("0.###", Inv)).Append(i == 0 ? " m " : " l ");
            }
            sb.Append("S\n");
        }
        sb.Append("Q\n");
        return sb.ToString();
    }
}
