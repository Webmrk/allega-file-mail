using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using PdfSharp.Pdf.Advanced;
using PdfSharp.Pdf.IO;

namespace AllegaFileGrandi
{
    internal sealed class PdfPart
    {
        public string Path, Name;
        public long Size;
        public int FromPage, ToPage;
    }

    internal static class PdfTools
    {
        // ------------------------------------------------------------ ricompressione immagini interne
        static PdfItem Deref(PdfItem it) => it is PdfReference r ? r.Value : it;

        static int ColorComponents(PdfItem csItem)
        {
            var cs = Deref(csItem);
            if (cs is PdfName n)
            {
                if (n.Value == "/DeviceRGB" || n.Value == "/CalRGB") return 3;
                if (n.Value == "/DeviceGray" || n.Value == "/CalGray") return 1;
                return 0;
            }
            if (cs is PdfArray a && a.Elements.Count >= 2)
            {
                var kind = Deref(a.Elements[0]) as PdfName;
                if (kind == null) return 0;
                if (kind.Value == "/CalRGB") return 3;
                if (kind.Value == "/CalGray") return 1;
                if (kind.Value == "/ICCBased" && Deref(a.Elements[1]) is PdfDictionary icc)
                {
                    int nn = icc.Elements.GetInteger("/N");
                    return nn == 3 || nn == 1 ? nn : 0;
                }
            }
            return 0; // CMYK, Indexed, Lab...: non toccati
        }

        static List<string> Filters(PdfDictionary d)
        {
            var f = Deref(d.Elements["/Filter"]);
            var list = new List<string>();
            if (f is PdfName n) list.Add(n.Value);
            else if (f is PdfArray a) foreach (var x in a.Elements) if (Deref(x) is PdfName xn) list.Add(xn.Value);
            return list;
        }

        static byte[] Inflate(byte[] data)
        {
            // flusso zlib: saltiamo i 2 byte di intestazione
            using (var ms = new MemoryStream(data, 2, data.Length - 2))
            using (var ds = new DeflateStream(ms, CompressionMode.Decompress))
            using (var o = new MemoryStream()) { ds.CopyTo(o); return o.ToArray(); }
        }

        static byte[] UnPredictPng(byte[] data, int colors, int columns)
        {
            int bpp = colors, rowLen = colors * columns;
            int rows = data.Length / (rowLen + 1);
            var o = new byte[rows * rowLen];
            for (int r = 0; r < rows; r++)
            {
                int ft = data[r * (rowLen + 1)];
                int src = r * (rowLen + 1) + 1, dst = r * rowLen, prev = dst - rowLen;
                for (int i = 0; i < rowLen; i++)
                {
                    int raw = data[src + i];
                    int a = i >= bpp ? o[dst + i - bpp] : 0;
                    int b = r > 0 ? o[prev + i] : 0;
                    int c = r > 0 && i >= bpp ? o[prev + i - bpp] : 0;
                    int v;
                    switch (ft)
                    {
                        case 0: v = raw; break;
                        case 1: v = raw + a; break;
                        case 2: v = raw + b; break;
                        case 3: v = raw + ((a + b) >> 1); break;
                        case 4:
                            int pp = a + b - c, pa = Math.Abs(pp - a), pb = Math.Abs(pp - b), pc = Math.Abs(pp - c);
                            v = raw + (pa <= pb && pa <= pc ? a : pb <= pc ? b : c); break;
                        default: throw new InvalidDataException("predictor");
                    }
                    o[dst + i] = (byte)v;
                }
            }
            return o;
        }

        static Bitmap RawToBitmap(byte[] px, int w, int h, int comps)
        {
            var bmp = new Bitmap(w, h, PixelFormat.Format24bppRgb);
            var bd = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.WriteOnly, PixelFormat.Format24bppRgb);
            try
            {
                var row = new byte[bd.Stride];
                for (int y = 0; y < h; y++)
                {
                    int s = y * w * comps;
                    for (int x = 0; x < w; x++)
                    {
                        int o = x * 3;
                        if (comps == 3) { row[o] = px[s + x * 3 + 2]; row[o + 1] = px[s + x * 3 + 1]; row[o + 2] = px[s + x * 3]; }
                        else { row[o] = row[o + 1] = row[o + 2] = px[s + x]; }
                    }
                    Marshal.Copy(row, 0, bd.Scan0 + y * bd.Stride, row.Length);
                }
            }
            finally { bmp.UnlockBits(bd); }
            return bmp;
        }

        public static void RecompressImages(string inPath, string outPath, Preset p, Action<string> progress)
        {
            using (var doc = PdfReader.Open(inPath, PdfDocumentOpenMode.Modify))
            {
                var all = doc.Internals.GetAllObjects();
                // immagini usate come maschere (SMask/Mask): non vanno convertite
                var masks = new HashSet<PdfObjectID>();
                foreach (var o in all)
                    if (o is PdfDictionary d0 && d0.Stream != null)
                        foreach (var k in new[] { "/SMask", "/Mask" })
                            if (d0.Elements[k] is PdfReference mr) masks.Add(mr.ObjectID);

                var imgs = new List<PdfDictionary>();
                foreach (var o in all)
                    if (o is PdfDictionary d && d.Stream != null && d.Elements.GetName("/Subtype") == "/Image"
                        && (d.Reference == null || !masks.Contains(d.Reference.ObjectID)))
                        imgs.Add(d);

                int done = 0;
                foreach (var d in imgs)
                {
                    progress?.Invoke($"immagine {++done} di {imgs.Count}");
                    try
                    {
                        byte[] raw = d.Stream.Value;
                        if (raw == null || raw.Length < 30 * 1024) continue;
                        if (d.Elements.GetBoolean("/ImageMask") || Deref(d.Elements["/Mask"]) is PdfArray || d.Elements["/Decode"] != null) continue;
                        int w = d.Elements.GetInteger("/Width"), h = d.Elements.GetInteger("/Height");
                        int bpc = d.Elements.GetInteger("/BitsPerComponent");
                        int comps = ColorComponents(d.Elements["/ColorSpace"]);
                        if (comps == 0 || w <= 0 || h <= 0) continue;
                        var filters = Filters(d);
                        Bitmap source;
                        if (filters.Count == 1 && filters[0] == "/DCTDecode")
                        {
                            source = (Bitmap)ImageTools.Load(raw);
                        }
                        else if (filters.Count == 1 && filters[0] == "/FlateDecode" && bpc == 8)
                        {
                            if ((long)w * h < 200000) continue; // grafica piccola: meglio lasciarla nitida
                            var px = Inflate(raw);
                            var parms = Deref(d.Elements["/DecodeParms"]) as PdfDictionary;
                            int pred = parms != null && parms.Elements["/Predictor"] != null ? parms.Elements.GetInteger("/Predictor") : 1;
                            if (pred >= 10) px = UnPredictPng(px, comps, w);
                            else if (pred != 1) continue;
                            if (px.Length < (long)w * h * comps) continue;
                            source = RawToBitmap(px, w, h, comps);
                        }
                        else continue;

                        byte[] jpg; int nw, nh;
                        using (source)
                        using (var sc = ImageTools.DrawScaled(source, p.PdfMaxPx, true))
                        {
                            jpg = ImageTools.EncodeJpeg(sc, p.PdfQ);
                            nw = sc.Width; nh = sc.Height;
                        }
                        if (jpg.Length > raw.Length * 0.9) continue;

                        d.Stream.Value = jpg;
                        d.Elements.SetName("/Filter", "/DCTDecode");
                        d.Elements.Remove("/DecodeParms");
                        d.Elements.SetInteger("/Width", nw);
                        d.Elements.SetInteger("/Height", nh);
                        d.Elements.SetName("/ColorSpace", "/DeviceRGB");
                        d.Elements.SetInteger("/BitsPerComponent", 8);
                        d.Elements.SetInteger("/Length", jpg.Length);
                    }
                    catch (Exception ex) { Log.Write("Immagine PDF saltata: " + ex.Message); }
                }
                Prepare(doc);
                doc.Save(outPath);
            }
        }

        static void Prepare(PdfDocument doc)
        {
            doc.Options.CompressContentStreams = true;
            doc.Options.NoCompression = false;
            doc.Options.UseFlateDecoderForJpegImages = PdfUseFlateDecoderForJpegImages.Never;
        }

        // ------------------------------------------------------------ compressione forte: pagine -> immagini
        public static void Rasterize(string inPath, string outPath, Preset p, Action<string> progress)
        {
            Pdfium.EnsureLoaded();
            PdfiumRender.Rasterize(inPath, outPath, p, progress);
        }

        internal static void AddJpegPage(PdfDocument outDoc, byte[] jpg, double widthPt, double heightPt, List<MemoryStream> keepAlive)
        {
            var page = outDoc.AddPage();
            page.Width = XUnit.FromPoint(widthPt);
            page.Height = XUnit.FromPoint(heightPt);
            var ms = new MemoryStream(jpg);
            keepAlive.Add(ms);
            using (var gfx = XGraphics.FromPdfPage(page))
            using (var img = XImage.FromStream(ms))
                gfx.DrawImage(img, 0, 0, widthPt, heightPt);
        }

        // ------------------------------------------------------------ divisione
        public static int PageCount(string path)
        {
            try { using (var d = PdfReader.Open(path, PdfDocumentOpenMode.Import)) return d.PageCount; }
            catch { return 0; }
        }

        /// <summary>mode "pages" (ogni n pagine) o "size" (parti &lt;= maxBytes).</summary>
        public static List<PdfPart> Split(string path, string name, string mode, int pagesPerPart, long maxBytes, string outDir, Action<string> progress)
        {
            using (var src = PdfReader.Open(path, PdfDocumentOpenMode.Import))
            {
                int n = src.PageCount;
                long fileSize = new FileInfo(path).Length;
                var ranges = new List<int[]>();
                if (mode == "pages")
                {
                    for (int s = 0; s < n; s += pagesPerPart) ranges.Add(new[] { s, Math.Min(n, s + pagesPerPart) });
                }
                else
                {
                    int s = 0;
                    while (s < n)
                    {
                        progress?.Invoke($"calcolo parti: pagina {s + 1} di {n}");
                        // ricerca esponenziale + binaria del numero massimo di pagine che sta nel limite
                        int good = 1; int? bad = null;
                        int step = Math.Max(1, (int)Math.Round((double)n * maxBytes / Math.Max(1, fileSize)));
                        int tryN = Math.Min(n - s, step);
                        int start = s;
                        bool Fits(int k) => Build(src, start, start + k).Length <= maxBytes;
                        if (tryN > 1 && Fits(tryN))
                        {
                            good = tryN;
                            while (good < n - s)
                            {
                                int t = Math.Min(n - s, good * 2);
                                if (Fits(t)) good = t; else { bad = t; break; }
                            }
                        }
                        else bad = tryN > 1 ? tryN : (int?)null;
                        if (bad != null)
                            while (bad.Value - good > 1) { int mid = (good + bad.Value) >> 1; if (Fits(mid)) good = mid; else bad = mid; }
                        ranges.Add(new[] { s, s + good });
                        s += good;
                    }
                }
                var baseName = System.IO.Path.GetFileNameWithoutExtension(name);
                int total = ranges.Count;
                var parts = new List<PdfPart>();
                for (int i = 0; i < total; i++)
                {
                    int a = ranges[i][0], b = ranges[i][1];
                    progress?.Invoke($"creo parte {i + 1} di {total}");
                    var bytes = Build(src, a, b);
                    var partName = $"{baseName} - parte {i + 1} di {total} (pag {a + 1}-{b}).pdf";
                    var outPath = Compressor.UniquePath(outDir, partName);
                    File.WriteAllBytes(outPath, bytes);
                    parts.Add(new PdfPart { Path = outPath, Name = partName, Size = bytes.Length, FromPage = a + 1, ToPage = b });
                }
                return parts;
            }
        }

        static byte[] Build(PdfDocument src, int from, int to)
        {
            using (var d = new PdfDocument())
            {
                Prepare(d);
                for (int i = from; i < to; i++) d.AddPage(src.Pages[i]);
                using (var ms = new MemoryStream()) { d.Save(ms, false); return ms.ToArray(); }
            }
        }
    }
}
