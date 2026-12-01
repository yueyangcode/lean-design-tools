using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;

namespace LeanDesignTools
{
    public static class SelectionImageExporter
    {
        public static Size OutputSize(int width, int nativeWidth, int nativeHeight)
        {
            if (width < 1 || width > 8192 || nativeWidth < 1 || nativeHeight < 1)
                throw new InvalidOperationException("图片宽度需为 1–8192 像素。");
            var height = Math.Max(1d, Math.Round((double)width * nativeHeight / nativeWidth));
            if (height > 8192 || width * height > 32000000)
                throw new InvalidOperationException("导出图片过大，请减小像素宽度。");
            return new Size(width, (int)height);
        }

        public static void Export(dynamic range, dynamic presentation, string path, int width)
        {
            if ((int)range.Count < 1) throw new InvalidOperationException("请先选择要导出的对象。");
            if (width < 1 || width > 8192) throw new InvalidOperationException("图片宽度需为 1–8192 像素。");
            float slideWidth = presentation.PageSetup.SlideWidth;
            float slideHeight = presentation.PageSetup.SlideHeight;
            var temporary = Path.Combine(Path.GetTempPath(), "LeanDesignTools-" + Guid.NewGuid().ToString("N") + ".png");
            try
            {
                var baseWidth = Math.Max(1, (int)Math.Round(slideWidth));
                var baseHeight = Math.Max(1, (int)Math.Round(slideHeight));
                // Native export preserves multi-selection layout and effects; its scale is relative to the slide.
                range.Export(temporary, 2, baseWidth, baseHeight, 1);
                double factor;
                using (var native = Image.FromFile(temporary))
                {
                    OutputSize(width, native.Width, native.Height);
                    factor = (double)width / native.Width;
                }
                range.Export(temporary, 2, checked((int)Math.Ceiling(baseWidth * factor)),
                    checked((int)Math.Ceiling(baseHeight * factor)), 1);
                using (var native = Image.FromFile(temporary))
                {
                    var output = OutputSize(width, native.Width, native.Height);
                    using (var image = new Bitmap(output.Width, output.Height, PixelFormat.Format32bppArgb))
                    {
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
