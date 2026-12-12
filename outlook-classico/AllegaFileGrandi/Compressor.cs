using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.RegularExpressions;

namespace AllegaFileGrandi
{
    internal sealed class Preset
    {
        public string Key, Label;
        public int MaxPx, Q, PdfMaxPx, PdfQ, Dpi;

        public static readonly Preset[] All =
        {
            new Preset { Key = "alta",       Label = "Alta qualità",         MaxPx = 2560, Q = 85, PdfMaxPx = 2200, PdfQ = 80, Dpi = 150 },
            new Preset { Key = "bilanciata", Label = "Bilanciata",           MaxPx = 1920, Q = 75, PdfMaxPx = 1600, PdfQ = 70, Dpi = 120 },
            new Preset { Key = "massima",    Label = "Massima compressione", MaxPx = 1280, Q = 60, PdfMaxPx = 1100, PdfQ = 55, Dpi = 96 },
            new Preset { Key = "nessuna",    Label = "Nessuna compressione (solo divisione)" },
        };
        public bool Off => Key == "nessuna";
        public override string ToString() => Label;
    }

    internal sealed class OptimizeResult
    {
        public string Path, Name, Method, Note;
        public long Original, Size;
        public int SplitParts;
    }

    internal static class Compressor
    {
        static readonly string[] IMG = { "jpg", "jpeg", "png", "bmp" };
        static readonly string[] OFFICE = { "docx", "docm", "xlsx", "xlsm", "pptx", "pptm", "odt", "ods", "odp" };
        // formati gia' compressi: lo ZIP non li riduce
        static readonly string[] ALREADY = { "zip", "rar", "7z", "gz", "tgz", "bz2", "xz", "mp4", "mov", "m4v", "avi", "mkv", "webm", "wmv", "mp3", "m4a", "aac", "ogg", "opus", "flac", "heic", "heif", "gif", "jfif", "avif", "msi", "apk", "jar", "epub", "webp" };

        public static string Ext(string name) => System.IO.Path.GetExtension(name).TrimStart('.').ToLowerInvariant();

        public static string Classify(string name)
        {
            var e = Ext(name);
            if (e == "pdf") return "pdf";
            if (IMG.Contains(e)) return "image";
            if (OFFICE.Contains(e)) return "office";
            if (ALREADY.Contains(e)) return "compressed";
            return "zippable";
        }

        /// <summary>Ottimizza un file. Se la compressione non conviene restituisce il file originale.</summary>
        public static OptimizeResult Optimize(string inPath, string name, string outDir, Preset p, bool pdfRaster, Action<string> progress)
        {
            long size = new FileInfo(inPath).Length;
            OptimizeResult Keep(string note) => new OptimizeResult { Path = inPath, Name = name, Original = size, Size = size, Method = "nessuna", Note = note };
            if (p.Off) return Keep("Compressione disattivata");

            string kind = Classify(name);
            string method, outName = name;
            string outPath;
            try
            {
                switch (kind)
                {
                    case "image":
                        method = "Immagine ridimensionata e ricompressa";
                        outPath = CompressImage(inPath, name, outDir, p, out outName);
                        break;
                    case "pdf":
                        method = pdfRaster ? "PDF convertito in immagini" : "Immagini interne del PDF ricompresse";
                        outPath = UniquePath(outDir, name);
                        if (pdfRaster) PdfTools.Rasterize(inPath, outPath, p, progress);
                        else PdfTools.RecompressImages(inPath, outPath, p, progress);
                        break;
                    case "office":
                        method = "Immagini interne del documento ricompresse";
                        outPath = UniquePath(outDir, name);
                        CompressOffice(inPath, outPath, p, progress);
                        break;
                    case "compressed":
                        return Keep("Formato già compresso: non si può ridurre ancora qui");
                    default:
                        method = "Compresso in ZIP";
                        outName = name + ".zip";
                        outPath = UniquePath(outDir, outName);
                        using (var za = ZipFile.Open(outPath, ZipArchiveMode.Create))
                            za.CreateEntryFromFile(inPath, name, CompressionLevel.Optimal);
                        break;
                }
            }
            catch (Exception ex)
            {
                Log.Write("Ottimizzazione " + name + ": " + ex);
                var msg = ex.Message ?? "";
                bool pwd = Regex.IsMatch(msg, "encrypt|password|protett", RegexOptions.IgnoreCase);
                return Keep(pwd ? "PDF protetto da password: non modificabile" : "Non ottimizzabile (" + msg + ")");
            }
            long outSize = new FileInfo(outPath).Length;
            if (outSize >= size * 0.95) { TryDelete(outPath); return Keep("Già ottimizzato: la compressione non riduce il file"); }
            return new OptimizeResult { Path = outPath, Name = outName, Original = size, Size = outSize, Method = method, Note = "" };
        }

        // ------------------------------------------------------------ immagini
        static string CompressImage(string inPath, string name, string outDir, Preset p, out string outName)
        {
            var bytes = File.ReadAllBytes(inPath);
            using (var ms = new MemoryStream(bytes))
            using (var orig = System.Drawing.Image.FromStream(ms, true, true))
            using (var full = new System.Drawing.Bitmap(orig))
            {
                ImageTools.ApplyExifOrientation(orig, full);
                var e = Ext(name);
                bool isJpg = e == "jpg" || e == "jpeg";
                outName = name;
                byte[] outBytes;
                using (var scaled = ImageTools.DrawScaled(full, p.MaxPx, false))
                {
                    if (!isJpg && ImageTools.HasAlpha(scaled))
                        outBytes = ImageTools.EncodePng(scaled); // trasparenza: resta PNG (solo ridimensionato)
                    else
                    {
                        if (!isJpg) outName = System.IO.Path.GetFileNameWithoutExtension(name) + ".jpg";
                        using (var flat = ImageTools.DrawScaled(full, p.MaxPx, true))
                            outBytes = ImageTools.EncodeJpeg(flat, p.Q);
                    }
                }
                var outPath = UniquePath(outDir, outName);
                File.WriteAllBytes(outPath, outBytes);
                return outPath;
            }
        }

        // ------------------------------------------------------------ Office (docx/xlsx/pptx/odt...)
        static readonly Regex MediaPath = new Regex(@"^(word|ppt|xl)/media/|^Pictures/", RegexOptions.IgnoreCase);
        static readonly Regex MediaExt = new Regex(@"\.(jpe?g|png)$", RegexOptions.IgnoreCase);

        static void CompressOffice(string inPath, string outPath, Preset p, Action<string> progress)
        {
            File.Copy(inPath, outPath, true);
            using (var za = ZipFile.Open(outPath, ZipArchiveMode.Update))
            {
                var media = za.Entries.Where(en => MediaPath.IsMatch(en.FullName) && MediaExt.IsMatch(en.FullName)).ToList();
                int i = 0;
                foreach (var en in media)
                {
                    progress?.Invoke($"immagine {++i} di {media.Count}");
                    try
                    {
                        if (en.Length < 50 * 1024) continue;
                        byte[] data;
                        using (var s = en.Open()) using (var ms = new MemoryStream()) { s.CopyTo(ms); data = ms.ToArray(); }
                        bool isJpg = Regex.IsMatch(en.FullName, @"\.jpe?g$", RegexOptions.IgnoreCase);
                        byte[] nb;
                        using (var img = ImageTools.Load(data))
                        {
                            if (!isJpg && Math.Max(img.Width, img.Height) <= p.MaxPx) continue; // PNG piccola: lasciala
                            using (var sc = ImageTools.DrawScaled(img, p.MaxPx, isJpg))
                                nb = isJpg ? ImageTools.EncodeJpeg(sc, p.Q) : ImageTools.EncodePng(sc);
                        }
                        if (nb.Length >= data.Length * 0.9) continue;
                        var full = en.FullName;
                        en.Delete();
                        var ne = za.CreateEntry(full, CompressionLevel.NoCompression);
                        using (var s = ne.Open()) s.Write(nb, 0, nb.Length);
                    }
                    catch (Exception ex) { Log.Write("Immagine Office saltata " + en.FullName + ": " + ex.Message); }
                }
            }
        }

        // ------------------------------------------------------------ utilita'
        public static string UniquePath(string dir, string name)
        {
            foreach (var c in System.IO.Path.GetInvalidFileNameChars()) name = name.Replace(c, '_');
            var path = System.IO.Path.Combine(dir, name);
            int n = 1;
            while (File.Exists(path))
                path = System.IO.Path.Combine(dir, System.IO.Path.GetFileNameWithoutExtension(name) + $" ({++n})" + System.IO.Path.GetExtension(name));
            return path;
        }

        public static void TryDelete(string path) { try { File.Delete(path); } catch { } }

        public static string FmtSize(long n)
        {
            string[] u = { "B", "KB", "MB", "GB" };
            double v = n; int i = 0;
            while (v >= 1024 && i < u.Length - 1) { v /= 1024; i++; }
            return (i == 0 ? v.ToString("0") : v.ToString(v < 10 ? "0.00" : "0.0", new System.Globalization.CultureInfo("it-IT"))) + " " + u[i];
        }
    }
}
