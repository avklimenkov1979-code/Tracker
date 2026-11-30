// Подготовка страницы скана к распознаванию (встраивается в dogovory_pdf.ps1, компилируется PowerShell через Add-Type).
// Пишется на C# 5 (без $"", out var и т. п.) — так его компилирует Windows PowerShell 5.1 без установки чего-либо.
//   1) серое изображение (прозрачное — белым);
//   2) выравнивание фона: тени, желтизна, серая бумага, неровная засветка убираются делением на оценку фона по блокам;
//   3) растяжение контраста по гистограмме (бледный текст становится чёрным);
//   4) выравнивание перекоса (от -6 до +6 градусов) по профилю строк;
//   5) варианты: «улучшенный» (с повышением резкости) и «чёрно-белый» (адаптивный порог Саувола, удаление одиночных точек).
using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;

public static class OcrPrep
{
    public static string LastInfo = "";

    public static byte[] Gray(Bitmap b, out int w, out int h)
    {
        w = b.Width; h = b.Height;
        BitmapData d = b.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
        int stride = d.Stride;
        byte[] raw = new byte[stride * h];
        Marshal.Copy(d.Scan0, raw, 0, raw.Length);
        b.UnlockBits(d);
        byte[] g = new byte[w * h];
        for (int y = 0; y < h; y++)
        {
            int o = y * stride, q = y * w;
            for (int x = 0; x < w; x++)
            {
                int i = o + x * 4;
                int a = raw[i + 3];
                int v = (raw[i + 2] * 299 + raw[i + 1] * 587 + raw[i] * 114) / 1000;
                v = (v * a + 255 * (255 - a)) / 255;
                g[q + x] = (byte)v;
            }
        }
        return g;
    }

    public static Bitmap ToBitmap(byte[] g, int w, int h)
    {
        Bitmap b = new Bitmap(w, h, PixelFormat.Format32bppArgb);
        BitmapData d = b.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.WriteOnly, PixelFormat.Format32bppArgb);
        int stride = d.Stride;
        byte[] raw = new byte[stride * h];
        for (int y = 0; y < h; y++)
        {
            int o = y * stride, q = y * w;
            for (int x = 0; x < w; x++)
            {
                int i = o + x * 4;
                byte v = g[q + x];
                raw[i] = v; raw[i + 1] = v; raw[i + 2] = v; raw[i + 3] = 255;
            }
        }
        Marshal.Copy(raw, 0, d.Scan0, raw.Length);
        b.UnlockBits(d);
        return b;
    }

    // фон: в каждом блоке BxB — яркость бумаги (90-й процентиль), затем билинейно на каждый пиксель; пиксель делится на фон
    public static byte[] NormalizeBackground(byte[] g, int w, int h)
    {
        int B = Math.Max(24, Math.Min(w, h) / 40);
        int bw = (w + B - 1) / B, bh = (h + B - 1) / B;
        double[] bg = new double[bw * bh];
        int[] hist = new int[256];
        for (int by = 0; by < bh; by++)
            for (int bx = 0; bx < bw; bx++)
            {
                Array.Clear(hist, 0, 256);
                int x0 = bx * B, y0 = by * B, x1 = Math.Min(w, x0 + B), y1 = Math.Min(h, y0 + B), n = 0;
                for (int y = y0; y < y1; y++) for (int x = x0; x < x1; x++) { hist[g[y * w + x]]++; n++; }
                int need = (int)(n * 0.9), acc = 0, v = 255;
                for (int k = 0; k < 256; k++) { acc += hist[k]; if (acc >= need) { v = k; break; } }
                bg[by * bw + bx] = Math.Max(v, 40);
            }
        byte[] r = new byte[w * h];
        for (int y = 0; y < h; y++)
        {
            double fy = (y + 0.5) / B - 0.5; int iy = (int)Math.Floor(fy); double ty = fy - iy;
            int ya = Clamp(iy, 0, bh - 1), yb = Clamp(iy + 1, 0, bh - 1);
            for (int x = 0; x < w; x++)
            {
                double fx = (x + 0.5) / B - 0.5; int ix = (int)Math.Floor(fx); double tx = fx - ix;
                int xa = Clamp(ix, 0, bw - 1), xb = Clamp(ix + 1, 0, bw - 1);
                double b0 = bg[ya * bw + xa] * (1 - tx) + bg[ya * bw + xb] * tx;
                double b1 = bg[yb * bw + xa] * (1 - tx) + bg[yb * bw + xb] * tx;
                double b = b0 * (1 - ty) + b1 * ty;
                double v = g[y * w + x] * 255.0 / b;
                r[y * w + x] = (byte)(v > 255 ? 255 : v);
            }
        }
        return r;
    }

    // контраст: самые тёмные 0,5 % — в чёрный, бумага (светлые 25 %) — в белый
    public static void Stretch(byte[] g)
    {
        int[] hist = new int[256];
        for (int i = 0; i < g.Length; i++) hist[g[i]]++;
        int lo = 0, hi = 255, acc = 0;
        for (int k = 0; k < 256; k++) { acc += hist[k]; if (acc >= g.Length * 0.005) { lo = k; break; } }
        acc = 0;
        for (int k = 255; k >= 0; k--) { acc += hist[k]; if (acc >= g.Length * 0.25) { hi = k; break; } }
        if (hi - lo < 30) return;
        byte[] map = new byte[256];
        for (int k = 0; k < 256; k++)
        {
            double t = (k - lo) / (double)(hi - lo);
            t = t < 0 ? 0 : (t > 1 ? 1 : t);
            map[k] = (byte)Math.Round(255 * Math.Pow(t, 1.2));
        }
        for (int i = 0; i < g.Length; i++) g[i] = map[g[i]];
    }

    // перекос: тёмные точки уменьшенного изображения проецируются на строки под разными углами, лучший угол — самые «резкие» строки
    public static double SkewAngle(byte[] g, int w, int h)
    {
        int step = Math.Max(1, w / 900);
        int sw = w / step, sh = h / step;
        System.Collections.Generic.List<int> xs = new System.Collections.Generic.List<int>();
        System.Collections.Generic.List<int> ys = new System.Collections.Generic.List<int>();
        for (int y = 0; y < sh; y++)
            for (int x = 0; x < sw; x++)
                if (g[(y * step) * w + x * step] < 110) { xs.Add(x); ys.Add(y); }
        if (xs.Count < 300) return 0;
        double best = -1, bestA = 0;
        // при ±6° сдвиг по вертикали до 0,11 ширины: запас с обеих сторон
        int off = (int)(0.11 * sw) + 1;
        int bins = sh + 2 * off + 2;
        double[] prof = new double[bins];
        for (double a = -6.0; a <= 6.0001; a += 0.2)
        {
            double t = a * Math.PI / 180, c = Math.Cos(t), s = Math.Sin(t);
            Array.Clear(prof, 0, bins);
            for (int i = 0; i < xs.Count; i++)
            {
                int k = (int)(ys[i] * c - xs[i] * s) + off;
                if (k >= 0 && k < bins) prof[k] += 1;
            }
            double sc = 0;
            for (int k = 1; k < bins; k++) { double d = prof[k] - prof[k - 1]; sc += d * d; }
            if (sc > best) { best = sc; bestA = a; }
        }
        // уточнение шагом 0,05
        double start = bestA - 0.2;
        for (double a = start; a <= start + 0.4001; a += 0.05)
        {
            double t = a * Math.PI / 180, c = Math.Cos(t), s = Math.Sin(t);
            Array.Clear(prof, 0, bins);
            for (int i = 0; i < xs.Count; i++)
            {
                int k = (int)(ys[i] * c - xs[i] * s) + off;
                if (k >= 0 && k < bins) prof[k] += 1;
            }
            double sc = 0;
            for (int k = 1; k < bins; k++) { double d = prof[k] - prof[k - 1]; sc += d * d; }
            if (sc > best) { best = sc; bestA = a; }
        }
        return Math.Abs(bestA) < 0.15 ? 0 : bestA;
    }

    public static Bitmap Rotate(Bitmap src, double angle)
    {
        Bitmap dst = new Bitmap(src.Width, src.Height, PixelFormat.Format32bppArgb);
        using (Graphics gr = Graphics.FromImage(dst))
        {
            gr.Clear(Color.White);
            gr.InterpolationMode = InterpolationMode.HighQualityBicubic;
            gr.TranslateTransform(src.Width / 2f, src.Height / 2f);
            gr.RotateTransform((float)(-angle));
            gr.TranslateTransform(-src.Width / 2f, -src.Height / 2f);
            gr.DrawImage(src, 0, 0, src.Width, src.Height);
        }
        return dst;
    }

    // резкость: g + 0,7 * (g - размытие 3x3)
    public static byte[] Sharpen(byte[] g, int w, int h)
    {
        byte[] r = new byte[g.Length];
        for (int y = 0; y < h; y++)
            for (int x = 0; x < w; x++)
            {
                int sum = 0, n = 0;
                for (int dy = -1; dy <= 1; dy++)
                {
                    int yy = y + dy; if (yy < 0 || yy >= h) continue;
                    for (int dx = -1; dx <= 1; dx++)
                    {
                        int xx = x + dx; if (xx < 0 || xx >= w) continue;
                        sum += g[yy * w + xx]; n++;
                    }
                }
                double v = g[y * w + x] + 0.7 * (g[y * w + x] - sum / (double)n);
                r[y * w + x] = (byte)(v < 0 ? 0 : (v > 255 ? 255 : v));
            }
        return r;
    }

    // адаптивный порог Саувола (окно ~ высота двух строк), затем удаление одиночных чёрных точек
    public static byte[] Binarize(byte[] g, int w, int h)
    {
        long[] s1 = new long[(w + 1) * (h + 1)];
        double[] s2 = new double[(w + 1) * (h + 1)];
        for (int y = 0; y < h; y++)
        {
            long r1 = 0; double r2 = 0;
            for (int x = 0; x < w; x++)
            {
                int v = g[y * w + x]; r1 += v; r2 += (double)v * v;
                s1[(y + 1) * (w + 1) + x + 1] = s1[y * (w + 1) + x + 1] + r1;
                s2[(y + 1) * (w + 1) + x + 1] = s2[y * (w + 1) + x + 1] + r2;
            }
        }
        int R = Math.Max(10, w / 120);
        byte[] r = new byte[g.Length];
        for (int y = 0; y < h; y++)
        {
            int y0 = Math.Max(0, y - R), y1 = Math.Min(h, y + R + 1);
            for (int x = 0; x < w; x++)
            {
                int x0 = Math.Max(0, x - R), x1 = Math.Min(w, x + R + 1);
                double n = (double)(x1 - x0) * (y1 - y0);
                double sum = s1[y1 * (w + 1) + x1] - s1[y0 * (w + 1) + x1] - s1[y1 * (w + 1) + x0] + s1[y0 * (w + 1) + x0];
                double sq = s2[y1 * (w + 1) + x1] - s2[y0 * (w + 1) + x1] - s2[y1 * (w + 1) + x0] + s2[y0 * (w + 1) + x0];
                double m = sum / n;
                double sd = Math.Sqrt(Math.Max(0, sq / n - m * m));
                double t = m * (1 + 0.25 * (sd / 128.0 - 1));
                r[y * w + x] = (byte)(g[y * w + x] < t && g[y * w + x] < 200 ? 0 : 255);
            }
        }
        // одиночные точки
        byte[] o = (byte[])r.Clone();
        for (int y = 1; y < h - 1; y++)
            for (int x = 1; x < w - 1; x++)
            {
                if (r[y * w + x] != 0) continue;
                int dark = 0;
                for (int dy = -1; dy <= 1; dy++) for (int dx = -1; dx <= 1; dx++) if (r[(y + dy) * w + x + dx] == 0) dark++;
                if (dark <= 1) o[y * w + x] = 255;
            }
        return o;
    }

    // вход — PNG/BMP страницы, выход — два варианта PNG: [0] улучшенный серый, [1] чёрно-белый
    public static byte[][] Prepare(byte[] image)
    {
        Bitmap src;
        // копия: GDI+ требует, чтобы поток жил, пока жив Bitmap, — делаем независимую копию
        using (MemoryStream ms = new MemoryStream(image))
        using (Bitmap tmp = new Bitmap(ms)) { src = new Bitmap(tmp); }
        int w, h;
        byte[] g = Gray(src, out w, out h);
        src.Dispose();
        g = NormalizeBackground(g, w, h);
        Stretch(g);
        double angle = SkewAngle(g, w, h);
        if (angle != 0)
        {
            Bitmap tmp = ToBitmap(g, w, h);
            Bitmap rot = Rotate(tmp, angle);
            tmp.Dispose();
            g = Gray(rot, out w, out h);
            rot.Dispose();
        }
        LastInfo = angle == 0 ? "фон, контраст" : "фон, контраст, перекос " + angle.ToString("0.0") + "°";
        byte[] enhanced = Sharpen(g, w, h);
        byte[] bw = Binarize(g, w, h);
        return new byte[][] { Png(enhanced, w, h), Png(bw, w, h) };
    }

    static byte[] Png(byte[] g, int w, int h)
    {
        using (Bitmap b = ToBitmap(g, w, h))
        using (MemoryStream ms = new MemoryStream())
        {
            b.Save(ms, ImageFormat.Png);
            return ms.ToArray();
        }
    }

    static int Clamp(int v, int a, int b) { return v < a ? a : (v > b ? b : v); }
}
