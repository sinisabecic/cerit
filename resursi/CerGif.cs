using System;
using System.Collections.Generic;
using System.IO;

// Animirani GIF za slajder banera u potpisu mejla (Cer IT 3.63.0). Kadrovi su BGRA (4 bajta po tacki, red po red).
// Svaki kadar ima svoju paletu (median cut, 256 boja) i blagi Floyd-Steinberg dithering; LZW kompresija po GIF89a;
// NETSCAPE2.0 = beskonacno ponavljanje. Prvi kadar koristi globalnu paletu (stariji programi prikazu bar prvi kadar).
public static class CerGif {
    // prelaz izmedju dva kadra (t = 0..1)
    public static byte[] Blend(byte[] a, byte[] b, double t) {
        byte[] r = new byte[a.Length];
        double u = 1.0 - t;
        for (int i = 0; i < a.Length; i++) { r[i] = (byte)Math.Round(a[i] * u + b[i] * t); }
        return r;
    }

    sealed class Box {
        public int R0, R1, G0, G1, B0, B1; public long N;
    }

    static int Bin(int r, int g, int b) { return ((r >> 3) << 10) | ((g >> 3) << 5) | (b >> 3); }

    // median cut nad histogramom (5 bita po boji); vraca paletu 256 x 3 (RGB)
    static byte[] Palette(byte[] px, out int used) {
        long[] cnt = new long[32768]; long[] sr = new long[32768]; long[] sg = new long[32768]; long[] sb = new long[32768];
        for (int i = 0; i + 3 < px.Length; i += 4) {
            int b = px[i], g = px[i + 1], r = px[i + 2];
            int k = Bin(r, g, b);
            cnt[k]++; sr[k] += r; sg[k] += g; sb[k] += b;
        }
        List<Box> boxes = new List<Box>();
        Box first = new Box { R0 = 0, R1 = 31, G0 = 0, G1 = 31, B0 = 0, B1 = 31 };
        Shrink(first, cnt);
        if (first.N > 0) { boxes.Add(first); }
        while (boxes.Count < 256) {
            int bi = -1; long best = 0;
            for (int i = 0; i < boxes.Count; i++) {
                Box x = boxes[i];
                int span = Math.Max(x.R1 - x.R0, Math.Max(x.G1 - x.G0, x.B1 - x.B0));
                if (span == 0) { continue; }
                long score = x.N * (span + 1);
                if (score > best) { best = score; bi = i; }
            }
            if (bi < 0) { break; }
            Box a = boxes[bi];
            int dr = a.R1 - a.R0, dg = a.G1 - a.G0, db = a.B1 - a.B0;
            int axis = (dr >= dg && dr >= db) ? 0 : (dg >= db ? 1 : 2);
            int lo = axis == 0 ? a.R0 : (axis == 1 ? a.G0 : a.B0);
            int hi = axis == 0 ? a.R1 : (axis == 1 ? a.G1 : a.B1);
            long half = a.N / 2, acc = 0; int cut = lo;
            for (int v = lo; v < hi; v++) {
                acc += Slice(a, cnt, axis, v);
                cut = v;
                if (acc >= half) { break; }
            }
            Box b1 = new Box { R0 = a.R0, R1 = a.R1, G0 = a.G0, G1 = a.G1, B0 = a.B0, B1 = a.B1 };
            Box b2 = new Box { R0 = a.R0, R1 = a.R1, G0 = a.G0, G1 = a.G1, B0 = a.B0, B1 = a.B1 };
            if (axis == 0) { b1.R1 = cut; b2.R0 = cut + 1; } else if (axis == 1) { b1.G1 = cut; b2.G0 = cut + 1; } else { b1.B1 = cut; b2.B0 = cut + 1; }
            Shrink(b1, cnt); Shrink(b2, cnt);
            boxes.RemoveAt(bi);
            if (b1.N > 0) { boxes.Add(b1); }
            if (b2.N > 0) { boxes.Add(b2); }
        }
        byte[] pal = new byte[768];
        used = Math.Max(1, boxes.Count);
        for (int i = 0; i < boxes.Count; i++) {
            Box x = boxes[i]; long n = 0, r = 0, g = 0, b = 0;
            for (int ri = x.R0; ri <= x.R1; ri++) {
                for (int gi = x.G0; gi <= x.G1; gi++) {
                    for (int bb = x.B0; bb <= x.B1; bb++) {
                        int k = (ri << 10) | (gi << 5) | bb;
                        if (cnt[k] == 0) { continue; }
                        n += cnt[k]; r += sr[k]; g += sg[k]; b += sb[k];
                    }
                }
            }
            if (n == 0) { continue; }
            pal[i * 3] = (byte)(r / n); pal[i * 3 + 1] = (byte)(g / n); pal[i * 3 + 2] = (byte)(b / n);
        }
        return pal;
    }
    static long Slice(Box a, long[] cnt, int axis, int v) {
        long n = 0;
        int r0 = axis == 0 ? v : a.R0, r1 = axis == 0 ? v : a.R1;
        int g0 = axis == 1 ? v : a.G0, g1 = axis == 1 ? v : a.G1;
        int b0 = axis == 2 ? v : a.B0, b1 = axis == 2 ? v : a.B1;
        for (int r = r0; r <= r1; r++) { for (int g = g0; g <= g1; g++) { for (int b = b0; b <= b1; b++) { n += cnt[(r << 10) | (g << 5) | b]; } } }
        return n;
    }
    // kutija se suzi na boje koje stvarno postoje; N = broj tacaka u njoj
    static void Shrink(Box x, long[] cnt) {
        int r0 = 32, r1 = -1, g0 = 32, g1 = -1, b0 = 32, b1 = -1; long n = 0;
        for (int r = x.R0; r <= x.R1; r++) {
            for (int g = x.G0; g <= x.G1; g++) {
                for (int b = x.B0; b <= x.B1; b++) {
                    long c = cnt[(r << 10) | (g << 5) | b];
                    if (c == 0) { continue; }
                    n += c;
                    if (r < r0) { r0 = r; } if (r > r1) { r1 = r; }
                    if (g < g0) { g0 = g; } if (g > g1) { g1 = g; }
                    if (b < b0) { b0 = b; } if (b > b1) { b1 = b; }
                }
            }
        }
        x.N = n;
        if (n > 0) { x.R0 = r0; x.R1 = r1; x.G0 = g0; x.G1 = g1; x.B0 = b0; x.B1 = b1; }
    }

    // tacke -> indeksi palete (najbliza boja; dithering jacine 0.75)
    static byte[] Map(byte[] px, int w, int h, byte[] pal, int used) {
        int[] cache = new int[32768];
        for (int i = 0; i < cache.Length; i++) { cache[i] = -1; }
        byte[] idx = new byte[w * h];
        float[] e0 = new float[(w + 2) * 3]; float[] e1 = new float[(w + 2) * 3];
        const float k = 0.75f;
        for (int y = 0; y < h; y++) {
            Array.Clear(e1, 0, e1.Length);
            for (int x = 0; x < w; x++) {
                int p = (y * w + x) * 4;
                int ei = (x + 1) * 3;
                float r = px[p + 2] + e0[ei], g = px[p + 1] + e0[ei + 1], b = px[p] + e0[ei + 2];
                int ri = Clamp(r), gi = Clamp(g), bi = Clamp(b);
                int key = Bin(ri, gi, bi);
                int c = cache[key];
                if (c < 0) { c = Nearest(pal, used, ri, gi, bi); cache[key] = c; }
                idx[y * w + x] = (byte)c;
                float er = (r - pal[c * 3]) * k, eg = (g - pal[c * 3 + 1]) * k, eb = (b - pal[c * 3 + 2]) * k;
                e0[ei + 3] += er * 7 / 16f; e0[ei + 4] += eg * 7 / 16f; e0[ei + 5] += eb * 7 / 16f;
                e1[ei - 3] += er * 3 / 16f; e1[ei - 2] += eg * 3 / 16f; e1[ei - 1] += eb * 3 / 16f;
                e1[ei] += er * 5 / 16f; e1[ei + 1] += eg * 5 / 16f; e1[ei + 2] += eb * 5 / 16f;
                e1[ei + 3] += er / 16f; e1[ei + 4] += eg / 16f; e1[ei + 5] += eb / 16f;
            }
            float[] t = e0; e0 = e1; e1 = t;
        }
        return idx;
    }
    static int Clamp(float v) { return v < 0 ? 0 : (v > 255 ? 255 : (int)(v + 0.5f)); }
    static int Nearest(byte[] pal, int used, int r, int g, int b) {
        int best = 0, bd = int.MaxValue;
        for (int i = 0; i < used; i++) {
            int dr = pal[i * 3] - r, dg = pal[i * 3 + 1] - g, db = pal[i * 3 + 2] - b;
            int d = dr * dr * 2 + dg * dg * 4 + db * db * 3;
            if (d < bd) { bd = d; best = i; if (d == 0) { break; } }
        }
        return best;
    }

    // LZW (GIF, najmanja duzina koda 8) - po uzoru na compress / GIFENCOD
    sealed class Lzw {
        readonly Stream s; readonly byte[] blk = new byte[256]; int blkN;
        int acc, accBits, nBits, maxCode, freeEnt; bool clearFlg;
        const int Init = 9, MaxBits = 12, MaxMax = 4096, Clear = 256, Eoi = 257;
        public Lzw(Stream st) { s = st; }
        void Byte(int b) { blk[blkN++] = (byte)b; if (blkN == 255) { Flush(); } }
        void Flush() { if (blkN > 0) { s.WriteByte((byte)blkN); s.Write(blk, 0, blkN); blkN = 0; } }
        void Output(int code) {
            acc |= code << accBits; accBits += nBits;
            while (accBits >= 8) { Byte(acc & 0xFF); acc >>= 8; accBits -= 8; }
            if (clearFlg) { nBits = Init; maxCode = (1 << nBits) - 1; clearFlg = false; }
            else if (freeEnt > maxCode) { nBits++; maxCode = (nBits == MaxBits) ? MaxMax : (1 << nBits) - 1; }
        }
        public void Encode(byte[] idx) {
            s.WriteByte(8);
            nBits = Init; maxCode = (1 << nBits) - 1; freeEnt = Clear + 2; clearFlg = false; acc = 0; accBits = 0; blkN = 0;
            Dictionary<int, int> tab = new Dictionary<int, int>(5003);
            Output(Clear);
            int ent = idx[0];
            for (int i = 1; i < idx.Length; i++) {
                int c = idx[i];
                int key = (ent << 8) | c;
                int code;
                if (tab.TryGetValue(key, out code)) { ent = code; continue; }
                Output(ent);
                ent = c;
                if (freeEnt < MaxMax) { tab[key] = freeEnt++; }
                else { tab.Clear(); freeEnt = Clear + 2; clearFlg = true; Output(Clear); }
            }
            Output(ent);
            Output(Eoi);
            if (accBits > 0) { Byte(acc & 0xFF); acc = 0; accBits = 0; }
            Flush();
            s.WriteByte(0);
        }
    }

    static void U16(Stream s, int v) { s.WriteByte((byte)(v & 0xFF)); s.WriteByte((byte)((v >> 8) & 0xFF)); }

    // kadrovi (BGRA, w x h) i trajanje svakog u stotinkama sekunde -> GIF
    public static byte[] Encode(int w, int h, IList<byte[]> frames, IList<int> delaysCs) {
        if (w < 1 || h < 1 || w > 4000 || h > 4000) { throw new ArgumentException("Neispravna velicina slike."); }
        if (frames == null || frames.Count == 0) { throw new ArgumentException("Nema kadrova."); }
        using (MemoryStream ms = new MemoryStream()) {
            byte[] hd = { 0x47, 0x49, 0x46, 0x38, 0x39, 0x61 };
            ms.Write(hd, 0, hd.Length);
            int used0;
            if (frames[0] == null || frames[0].Length < w * h * 4) { throw new ArgumentException("Kadar 1 nema dovoljno tacaka."); }
            byte[] pal0 = Palette(frames[0], out used0);
            U16(ms, w); U16(ms, h);
            ms.WriteByte(0xF7); ms.WriteByte(0); ms.WriteByte(0);              // globalna paleta 256 boja
            ms.Write(pal0, 0, 768);
            if (frames.Count > 1) {
                ms.WriteByte(0x21); ms.WriteByte(0xFF); ms.WriteByte(11);
                byte[] ns = System.Text.Encoding.ASCII.GetBytes("NETSCAPE2.0");
                ms.Write(ns, 0, ns.Length);
                ms.WriteByte(3); ms.WriteByte(1); U16(ms, 0); ms.WriteByte(0);
            }
            Lzw lzw = new Lzw(ms);
            for (int f = 0; f < frames.Count; f++) {
                byte[] px = frames[f];
                if (px == null || px.Length < w * h * 4) { throw new ArgumentException("Kadar " + (f + 1) + " nema dovoljno tacaka."); }
                int used; byte[] pal;
                if (f == 0) { pal = pal0; used = used0; } else { pal = Palette(px, out used); }
                int d = (delaysCs != null && f < delaysCs.Count) ? delaysCs[f] : 300;
                ms.WriteByte(0x21); ms.WriteByte(0xF9); ms.WriteByte(4); ms.WriteByte(0x04); U16(ms, Math.Max(2, Math.Min(65535, d))); ms.WriteByte(0); ms.WriteByte(0);
                ms.WriteByte(0x2C); U16(ms, 0); U16(ms, 0); U16(ms, w); U16(ms, h);
                if (f == 0) { ms.WriteByte(0); } else { ms.WriteByte(0x87); ms.Write(pal, 0, 768); }
                lzw.Encode(Map(px, w, h, pal, used));
            }
            ms.WriteByte(0x3B);
            return ms.ToArray();
        }
    }
}
