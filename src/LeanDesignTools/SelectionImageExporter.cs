using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;

namespace LeanDesignTools
{
    public static class SelectionImageExporter
    {
        public static Size OutputSize(double widthPoints, double heightPoints, int dpi)
        {
            if (dpi < 1 || dpi > 2400 || double.IsNaN(widthPoints) || double.IsNaN(heightPoints) ||
                widthPoints < 0 || heightPoints < 0 || (widthPoints == 0 && heightPoints == 0))
                throw new InvalidOperationException("请设置 1–2400 DPI，并选择有效对象。");
            var width = Math.Max(1d, Math.Round(widthPoints * dpi / 72d, MidpointRounding.AwayFromZero));
            var height = Math.Max(1d, Math.Round(heightPoints * dpi / 72d, MidpointRounding.AwayFromZero));
            if (width > 8192 || height > 8192 || width * height > 32000000)
                throw new InvalidOperationException("图片过大，请降低 DPI（单边最多 8192 px，总计最多 3200 万像素）。");
            return new Size((int)width, (int)height);
        }

        public static SizeF SelectionSize(dynamic range, dynamic presentation)
        {
            if ((int)range.Count < 1) throw new InvalidOperationException("请先选择要导出的对象。");
            var temporary = Path.Combine(Path.GetTempPath(), "LeanDesignTools-bounds-" + Guid.NewGuid().ToString("N") + ".png");
            try
            {
                // Measure the native visual crop, including effects and rotated group contents.
                float slideWidth = presentation.PageSetup.SlideWidth;
                float slideHeight = presentation.PageSetup.SlideHeight;
                range.Export(temporary, 2, Math.Max(1, (int)Math.Ceiling(slideWidth * 300d / 96)),
                    Math.Max(1, (int)Math.Ceiling(slideHeight * 300d / 96)), 1);
                using (var image = Image.FromFile(temporary))
                    return new SizeF(image.Width * 72f / 300, image.Height * 72f / 300);
            }
            finally { if (File.Exists(temporary)) File.Delete(temporary); }
        }

        public static void Export(dynamic range, dynamic presentation, string path, int dpi)
        {
            SizeF bounds = SelectionSize(range, presentation);
            var output = OutputSize(bounds.Width, bounds.Height, dpi);
            float slideWidth = presentation.PageSetup.SlideWidth;
            float slideHeight = presentation.PageSetup.SlideHeight;
            var temporary = Path.Combine(Path.GetTempPath(), "LeanDesignTools-" + Guid.NewGuid().ToString("N") + ".png");
            try
            {
                // PowerPoint's shape export scale is relative to the slide, with a 96 DPI baseline.
                range.Export(temporary, 2, Math.Max(1, (int)Math.Ceiling(slideWidth * dpi / 96d)),
                    Math.Max(1, (int)Math.Ceiling(slideHeight * dpi / 96d)), 1);
                using (var native = Image.FromFile(temporary))
                {
                    using (var image = new Bitmap(output.Width, output.Height, PixelFormat.Format32bppArgb))
                    {
                        image.SetResolution(dpi, dpi);
                        using (var graphics = Graphics.FromImage(image))
                        {
                            graphics.CompositingMode = CompositingMode.SourceCopy;
                            graphics.InterpolationMode = InterpolationMode.HighQualityBicubic;
                            graphics.PixelOffsetMode = PixelOffsetMode.HighQuality;
                            graphics.DrawImage(native, new Rectangle(Point.Empty, output));
                        }
                        // Encode fully before touching the destination file.
                        using (var encoded = new MemoryStream())
                        {
                            image.Save(encoded, ImageFormat.Png);
                            File.WriteAllBytes(path, encoded.ToArray());
                        }
                    }
                }
            }
            finally
            {
                if (File.Exists(temporary)) File.Delete(temporary);
            }
        }
    }
}
