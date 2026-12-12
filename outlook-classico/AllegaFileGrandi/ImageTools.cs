using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;

namespace AllegaFileGrandi
{
    internal static class ImageTools
    {
        private static readonly ImageCodecInfo JpegCodec =
            ImageCodecInfo.GetImageEncoders().First(c => c.FormatID == ImageFormat.Jpeg.Guid);

        public static Size Scale(int w, int h, int maxPx)
        {
            double s = Math.Min(1.0, (double)maxPx / Math.Max(w, h));
            return new Size(Math.Max(1, (int)Math.Round(w * s)), Math.Max(1, (int)Math.Round(h * s)));
        }

        /// <summary>Ridimensiona (lato lungo max maxPx). whiteBg: sfondo bianco e niente trasparenza (per JPEG).</summary>
        public static Bitmap DrawScaled(Image src, int maxPx, bool whiteBg)
        {
            var sz = Scale(src.Width, src.Height, maxPx);
            var bmp = new Bitmap(sz.Width, sz.Height, whiteBg ? PixelFormat.Format24bppRgb : PixelFormat.Format32bppArgb);
            bmp.SetResolution(96, 96);
            using (var g = Graphics.FromImage(bmp))
            {
                if (whiteBg) g.Clear(Color.White); else g.Clear(Color.Transparent);
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.SmoothingMode = SmoothingMode.HighQuality;
                g.CompositingQuality = CompositingQuality.HighQuality;
                using (var attr = new ImageAttributes())
                {
                    attr.SetWrapMode(WrapMode.TileFlipXY); // niente bordo scuro sui lati
                    g.DrawImage(src, new Rectangle(0, 0, sz.Width, sz.Height), 0, 0, src.Width, src.Height, GraphicsUnit.Pixel, attr);
                }
            }
            return bmp;
        }

        public static byte[] EncodeJpeg(Image img, int quality)
        {
            using (var ms = new MemoryStream())
            using (var ep = new EncoderParameters(1))
            {
                ep.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, (long)quality);
                img.Save(ms, JpegCodec, ep);
                return ms.ToArray();
            }
        }

        public static byte[] EncodePng(Image img)
        {
            using (var ms = new MemoryStream()) { img.Save(ms, ImageFormat.Png); return ms.ToArray(); }
        }

        /// <summary>Carica un'immagine da byte senza tenere bloccato il file.</summary>
        public static Image Load(byte[] data)
        {
            using (var ms = new MemoryStream(data))
            using (var img = Image.FromStream(ms, true, true))
                return new Bitmap(img); // copia: lo stream si puo' chiudere
        }

        /// <summary>Applica la rotazione EXIF delle foto del telefono (tag 0x0112).</summary>
        public static void ApplyExifOrientation(Image original, Image target)
        {
            try
            {
                if (!original.PropertyIdList.Contains(0x0112)) return;
                int o = original.GetPropertyItem(0x0112).Value[0];
                RotateFlipType t;
                switch (o)
                {
                    case 2: t = RotateFlipType.RotateNoneFlipX; break;
                    case 3: t = RotateFlipType.Rotate180FlipNone; break;
                    case 4: t = RotateFlipType.Rotate180FlipX; break;
                    case 5: t = RotateFlipType.Rotate90FlipX; break;
                    case 6: t = RotateFlipType.Rotate90FlipNone; break;
                    case 7: t = RotateFlipType.Rotate270FlipX; break;
                    case 8: t = RotateFlipType.Rotate270FlipNone; break;
                    default: return;
                }
                target.RotateFlip(t);
            }
            catch { }
        }

        /// <summary>Vero se l'immagine ha pixel trasparenti (campionando ~250k pixel).</summary>
        public static bool HasAlpha(Bitmap bmp)
        {
            if (!Image.IsAlphaPixelFormat(bmp.PixelFormat)) return false;
            int w = bmp.Width, h = bmp.Height;
            int step = Math.Max(1, (int)Math.Floor(Math.Sqrt((double)w * h / 250000)));
            var data = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
            try
            {
                var row = new byte[w * 4];
                for (int y = 0; y < h; y += step)
                {
                    System.Runtime.InteropServices.Marshal.Copy(data.Scan0 + y * data.Stride, row, 0, row.Length);
                    for (int x = 3; x < row.Length; x += 4 * step) if (row[x] < 250) return true;
                }
                return false;
            }
            finally { bmp.UnlockBits(data); }
        }
    }
}
