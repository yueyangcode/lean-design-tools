using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace LeanDesignTools
{
    internal sealed class ImageExportDialog : Form
    {
        private readonly NumericUpDown _dpi;
        private readonly TextBox _path;
        private readonly Label _pixels;
        private readonly Button _export;
        private readonly SizeF _bounds;
        public int Dpi => (int)_dpi.Value;
        public string OutputPath { get; private set; }

        public ImageExportDialog(SizeF bounds, string initialPath, Font font)
        {
            _bounds = bounds;
            Font = font;
            Text = "导出所选对象";
            ClientSize = new Size(480, 222);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            StartPosition = FormStartPosition.CenterScreen;
            MaximizeBox = MinimizeBox = ShowInTaskbar = false;
            var dpiLabel = new Label { Text = "分辨率（DPI）", AutoSize = true, Location = new Point(16, 20) };
            _dpi = new NumericUpDown { Minimum = 1, Maximum = 2400, Value = 300, Increment = 50,
                Location = new Point(144, 16), Width = 112, AccessibleName = "导出分辨率（DPI）" };
            _pixels = new Label { Location = new Point(16, 53), Size = new Size(448, 39), AccessibleName = "预计像素" };
            var pathLabel = new Label { Text = "保存路径", AutoSize = true, Location = new Point(16, 98) };
            _path = new TextBox { Text = initialPath, Location = new Point(16, 122), Width = 356, AccessibleName = "保存路径" };
            var browse = new Button { Text = "浏览…", Location = new Point(384, 120), Width = 80, AccessibleName = "选择保存位置" };
            _export = new Button { Text = "导出", Location = new Point(292, 177), Width = 80 };
            var cancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Location = new Point(384, 177), Width = 80 };
            Controls.AddRange(new Control[] { dpiLabel, _dpi, _pixels, pathLabel, _path, browse, _export, cancel });
            AcceptButton = _export;
            CancelButton = cancel;
            _dpi.ValueChanged += (s, e) => UpdatePixels();
            browse.Click += (s, e) => BeginInvoke(new Action(Browse));
            _export.Click += (s, e) => BeginInvoke(new Action(ConfirmExport));
            UpdatePixels();
        }

        private void UpdatePixels()
        {
            try
            {
                var size = SelectionImageExporter.OutputSize(_bounds.Width, _bounds.Height, Dpi);
                _pixels.Text = $"预计像素：{size.Width} × {size.Height} px";
                _pixels.ForeColor = SystemColors.ControlText;
                _export.Enabled = true;
            }
            catch (InvalidOperationException ex)
            {
                _pixels.Text = ex.Message;
                _pixels.ForeColor = Color.Firebrick;
                _export.Enabled = false;
            }
        }

        private void Browse()
        {
            using (var save = new SaveFileDialog { Filter = "PNG 图片 (*.png)|*.png", DefaultExt = "png",
                AddExtension = true, OverwritePrompt = false, FileName = _path.Text, Title = "选择保存位置" })
                if (save.ShowDialog(this) == DialogResult.OK) _path.Text = save.FileName;
        }

        private void ConfirmExport()
        {
            try
            {
                UpdatePixels();
                if (!_export.Enabled) return;
                if (string.IsNullOrWhiteSpace(_path.Text)) throw new InvalidOperationException("请选择保存路径。");
                var path = Path.GetFullPath(_path.Text.Trim());
                if (Path.GetExtension(path) == string.Empty) path += ".png";
                if (!string.Equals(Path.GetExtension(path), ".png", StringComparison.OrdinalIgnoreCase))
                    throw new InvalidOperationException("请使用 .png 文件名。");
                if (!Directory.Exists(Path.GetDirectoryName(path))) throw new InvalidOperationException("保存文件夹不存在，请点击浏览选择路径。");
                if (File.Exists(path) && MessageBox.Show(this, "文件已存在，是否覆盖？", "导出图片",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
                OutputPath = path;
                DialogResult = DialogResult.OK;
                Close();
            }
            catch (Exception ex) { MessageBox.Show(this, ex.Message, "导出图片", MessageBoxButtons.OK, MessageBoxIcon.Information); }
        }
    }
}
