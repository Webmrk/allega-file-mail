using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Runtime.InteropServices;
using Docnet.Core;
using Docnet.Core.Models;
using PdfSharp.Pdf;

namespace AllegaFileGrandi
{
    /// <summary>Carica pdfium.dll giusto (64 o 32 bit, come Outlook) prima che Docnet lo cerchi.</summary>
    internal static class Pdfium
    {
        [DllImport("kernel32", SetLastError = true, CharSet = CharSet.Unicode)]
        static extern IntPtr LoadLibrary(string path);

        static bool _loaded;
        public static void EnsureLoaded()
        {
            if (_loaded) return;
            var dir = Path.Combine(Log.AddinDir, Environment.Is64BitProcess ? "x64" : "x86");
            var dll = Path.Combine(dir, "pdfium.dll");
            if (File.Exists(dll) && LoadLibrary(dll) == IntPtr.Zero)
                throw new Exception("Impossibile caricare pdfium.dll (errore " + Marshal.GetLastWin32Error() + ")");
            _loaded = true;
        }
    }

    internal static class PdfiumRender
    {
        public static void Rasterize(string inPath, string outPath, Preset p, Action<string> progress)
        {
            double scale = p.Dpi / 72.0;
            var keep = new List<MemoryStream>();
            try
            {
                using (var outDoc = new PdfDocument())
                using (var reader = DocLib.Instance.GetDocReader(inPath, new PageDimensions(scale)))
                {
                    outDoc.Options.CompressContentStreams = true;
                    outDoc.Options.UseFlateDecoderForJpegImages = PdfUseFlateDecoderForJpegImages.Never;
                    int n = reader.GetPageCount();
                    for (int i = 0; i < n; i++)
                    {
                        progress?.Invoke($"pagina {i + 1} di {n}");
                        using (var pr = reader.GetPageReader(i))
                        {
                            int w = pr.GetPageWidth(), h = pr.GetPageHeight();
                            byte[] bgra = pr.GetImage(RenderFlags.RenderAnnotations);
                            byte[] jpg;
                            using (var bmp = new Bitmap(w, h, PixelFormat.Format32bppArgb))
                            {
                                var bd = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.WriteOnly, PixelFormat.Format32bppArgb);
                                for (int y = 0; y < h; y++) Marshal.Copy(bgra, y * w * 4, bd.Scan0 + y * bd.Stride, w * 4);
                                bmp.UnlockBits(bd);
                                using (var flat = new Bitmap(w, h, PixelFormat.Format24bppRgb))
                                {
                                    using (var g = Graphics.FromImage(flat)) { g.Clear(Color.White); g.DrawImageUnscaled(bmp, 0, 0); }
                                    jpg = ImageTools.EncodeJpeg(flat, p.PdfQ);
                                }
                            }
                            PdfTools.AddJpegPage(outDoc, jpg, w / scale, h / scale, keep);
                        }
                    }
                    outDoc.Save(outPath);
                }
            }
            finally { foreach (var m in keep) m.Dispose(); }
        }
    }
}
