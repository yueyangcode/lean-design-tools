using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;

namespace LeanDesignTools
{
    public static class SlideExporter
    {
        public static int[] SelectedPages(dynamic window)
        {
            dynamic selection = window.Selection;
            if ((int)selection.Type != 1) // Editing a shape or text still means the current slide.
                return new[] { (int)window.View.Slide.SlideIndex };

            dynamic range = selection.SlideRange;
            int count = range.Count;
            if (count == 0) throw new InvalidOperationException("请先在缩略图中选择幻灯片。");
            var pages = new int[count];
            for (int i = 0; i < count; i++) pages[i] = range.Item(i + 1).SlideIndex;
            Array.Sort(pages);
            return pages;
        }

        public static void Export(dynamic source, int[] pages, string destination)
        {
            var path = Path.GetFullPath(destination);
            if (!string.Equals(Path.GetExtension(path), ".pptx", StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("请使用 .pptx 文件名。");
            if (string.Equals(path, (string)source.FullName, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("请另选文件名，避免覆盖当前演示文稿。");

            int count = source.Slides.Count;
            var keep = new HashSet<int>(pages);
            if (keep.Count == 0 || keep.Count != pages.Length || keep.Any(i => i < 1 || i > count))
                throw new InvalidOperationException("页码无效，请重新选择幻灯片。");

            var name = "LeanDesignTools-" + Guid.NewGuid().ToString("N") + ".pptx";
            var snapshot = Path.Combine(Path.GetTempPath(), name);
            var staged = Path.Combine(Path.GetDirectoryName(path), "export-" + name);
            try
            {
                // Work on a hidden copy to preserve masters, notes, animations and unsaved edits.
                source.SaveCopyAs(snapshot, 24);
                dynamic copy = source.Application.Presentations.Open(snapshot, 0, -1, 0);
                try
                {
                    dynamic slides = copy.Slides;
                    if ((int)slides.Count != count) throw new InvalidOperationException("副本页数不符，导出已停止。");
                    for (int i = count; i > 0; i--)
                        if (!keep.Contains(i)) slides.Item(i).Delete();
                    if ((int)slides.Count != keep.Count) throw new InvalidOperationException("导出页数不符，请重新选择。");
                    copy.SaveCopyAs(staged, 24);
                }
                finally
                {
                    try { copy.Saved = -1; }
                    finally { copy.Close(); }
                }
                if (File.Exists(path)) File.Replace(staged, path, null);
                else File.Move(staged, path);
            }
            finally
            {
                _ = DeleteTemporaryFile(snapshot);
                _ = DeleteTemporaryFile(staged);
            }
        }

        private static async Task DeleteTemporaryFile(string path)
        {
            // PowerPoint may hold a file until the add-in returns to the Office message loop.
            for (int attempt = 0; attempt < 8; attempt++)
            {
                if (attempt > 0) await Task.Delay(100 << (attempt - 1)).ConfigureAwait(false);
                try { File.Delete(path); return; }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }
        }
    }
}
