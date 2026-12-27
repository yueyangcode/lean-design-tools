using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;
using LeanDesignTools;

internal static class ShapeOperationSmokeTests
{
    public static void Run()
    {
        TestAlignmentAndDistribution();
        TestSizeDockRotateAndOrdering();
        TestPictureScaling();
        TestSelectionVectorAndStyleBrush();
        TestStyleBrushInteraction();
        TestEditSafety();
        TestPaneDisposal();
        TestImageOutputSize();
        TestSnapTextAndMargins();
        TestSplitAndCombine();
        Console.WriteLine("Shape operation smoke tests passed.");
    }

    private static Fixture NewFixture()
    {
        var app = new FakeApp();
        var a = app.Slide.Shapes.Add(new FakeShape(1, 10, 10, 30, 20));
        var b = app.Slide.Shapes.Add(new FakeShape(2, 50, 35, 10, 8));
        var c = app.Slide.Shapes.Add(new FakeShape(3, 80, 60, 20, 10));
        app.Select(a, b, c);
        typeof(DesignPane).GetField("PowerPoint", BindingFlags.Static | BindingFlags.NonPublic).SetValue(null, app);
        return new Fixture(app, a, b, c);
    }

    private static void TestAlignmentAndDistribution()
    {
        var f = NewFixture();
        ShapeOperations.Align(AlignMode.Left); Equal(f.B.Left, 10, "align left");
        f.B.Left = 50; ShapeOperations.Align(AlignMode.Center); Equal(f.B.Left, 20, "align center");
        f.B.Left = 50; ShapeOperations.Align(AlignMode.Right); Equal(f.B.Left, 30, "align right");
        ShapeOperations.Align(AlignMode.Top); Equal(f.B.Top, 10, "align top");
        f.B.Top = 35; ShapeOperations.Align(AlignMode.Middle); Equal(f.B.Top, 16, "align middle");
        f.B.Top = 35; ShapeOperations.Align(AlignMode.Bottom); Equal(f.B.Top, 22, "align bottom");

        f.A.Left = 0; f.A.Width = 10; f.B.Left = 15; f.B.Width = 10; f.C.Left = 40; f.C.Width = 10;
        ShapeOperations.Distribute(true); Equal(f.B.Left, 20, "distribute horizontal");
        f.A.Top = 0; f.A.Height = 10; f.B.Top = 15; f.B.Height = 10; f.C.Top = 40; f.C.Height = 10;
        ShapeOperations.Distribute(false); Equal(f.B.Top, 20, "distribute vertical");
    }

    private static void TestSizeDockRotateAndOrdering()
    {
        var f = NewFixture();
        f.B.LockAspectRatio = -1;
        ShapeOperations.MatchSize(true, false); Equal(f.B.Width, 30, "same width"); Equal(f.B.Height, 8, "same width keeps height");
        Equal(f.B.LockAspectRatio, -1, "match restores lock");
        f.B.LockAspectRatio = 0;
        f.B.Width = 10; ShapeOperations.MatchSize(false, true); Equal(f.B.Height, 20, "same height"); Equal(f.B.Width, 10, "same height keeps width");
        ShapeOperations.MatchSize(true, true); Equal(f.B.Width, 30, "same size width"); Equal(f.B.Height, 20, "same size height");

        f.App.Select(f.B); f.B.Width = 10; f.B.Height = 8;
        f.B.LockAspectRatio = -1;
        ShapeOperations.SetDimensions(2m, null); Equal(f.B.Width, 56.6929f, "set width in centimeters", 0.001f); Equal(f.B.Height, 8, "set width keeps height");
        ShapeOperations.SetDimensions(null, 1.5m); Equal(f.B.Height, 42.5197f, "set height in centimeters", 0.001f); Equal(f.B.Width, 56.6929f, "set height keeps width", 0.001f);

        Equal(f.B.LockAspectRatio, -1, "dimensions restore lock");
        f.B.LockAspectRatio = 0;
        f.B.Width = 10; f.B.Height = 8; f.App.Select(f.B);
        ShapeOperations.Dock(-1, 2); Equal(f.B.Left, 0, "dock left");
        ShapeOperations.Dock(0, 2); Equal(f.B.Left, 45, "dock horizontal center");
        ShapeOperations.Dock(1, 2); Equal(f.B.Left, 90, "dock right");
        ShapeOperations.Dock(2, -1); Equal(f.B.Top, 0, "dock top");
        ShapeOperations.Dock(2, 0); Equal(f.B.Top, 36, "dock vertical center");
        ShapeOperations.Dock(2, 1); Equal(f.B.Top, 72, "dock bottom");
        ShapeOperations.Dock(0, 0); Equal(f.B.Left, 45, "slide center x"); Equal(f.B.Top, 36, "slide center y");
        ShapeOperations.Stretch(true); Equal(f.B.Left, 0, "stretch horizontal left"); Equal(f.B.Width, 100, "stretch horizontal width");
        ShapeOperations.Stretch(false); Equal(f.B.Top, 0, "stretch vertical top"); Equal(f.B.Height, 80, "stretch vertical height");

        ShapeOperations.Rotate(90); Equal(f.B.Rotation, 90, "rotate right");
        ShapeOperations.Rotate(-90); Equal(f.B.Rotation, 0, "rotate left");
        ShapeOperations.Flip(true); Equal(f.B.LastFlip, 0, "flip horizontal");
        ShapeOperations.Flip(false); Equal(f.B.LastFlip, 1, "flip vertical");
        foreach (var command in new[] { 0, 2, 3, 1 }) { ShapeOperations.ZOrder(command); Equal(f.B.LastZOrder, command, "z-order " + command); }

        f.App.Select(f.A, f.B); var groupedRange = f.App.Selection.ShapeRange; ShapeOperations.Group(); True(groupedRange.GroupCalled, "group");
        f.App.Select(f.A); var ungroupedRange = f.App.Selection.ShapeRange; ShapeOperations.Ungroup(); True(ungroupedRange.UngroupCalled, "ungroup");
    }

    private static void TestPictureScaling()
    {
        var f = NewFixture();
        f.B.Type = 13;
        f.C.Type = 11;
        f.C.LockAspectRatio = -1;
        ShapeOperations.MatchSize(true, false);
        Equal(f.B.Width, 30, "picture matches width");
        Equal(f.B.Height, 24, "unlocked picture keeps ratio");
        Equal(f.C.Height, 15, "linked picture keeps its own ratio");
        Equal(f.B.LockAspectRatio, 0, "picture remains unlocked");
        ShapeOperations.MatchSize(false, true);
        Equal(f.B.Width, 25, "picture scales to height");
        Equal(f.C.Width, 40, "linked picture scales to height");
        f.App.Select(f.A, f.C);
        ShapeOperations.MatchSize(true, true);
        Equal(f.C.Width, 30, "exact size width");
        Equal(f.C.Height, 20, "exact size height");
        Equal(f.C.LockAspectRatio, -1, "exact size restores lock");
        f.App.Select(f.B);
        ShapeOperations.SetDimensions(2m, null);
        Equal(f.B.Height, 45.35433f, "cm width scales height", 0.001f);
        ShapeOperations.SetDimensions(null, 2m);
        Equal(f.B.Width, 70.86614f, "cm height scales width", 0.001f);
        ShapeOperations.Stretch(true);
        Equal(f.B.Height, 80, "horizontal fill scales height", 0.001f);
        f.App.Select(f.C);
        ShapeOperations.Stretch(false);
        Equal(f.C.Width, 120, "vertical fill scales width", 0.001f);
        f.App.Select(f.A, f.C);
        ShapeOperations.ApplyStyle(StylePart.Width);
        Equal(f.C.Height, 80, "picture brush still copies width only");
    }

    private static void TestSelectionVectorAndStyleBrush()
    {
        var f = NewFixture();
        ShapeOperations.SelectAll(); True(f.App.Slide.Shapes.SelectedAll, "select all");
        foreach (var id in new[] { "SelectionPane", "ShapesUnion", "ShapesCombine", "ShapesFragment", "ShapesIntersect", "ShapesSubtract" })
        {
            ShapeOperations.ExecuteMso(id, id == "SelectionPane" ? 0 : 2);
            True(f.App.CommandBars.Executed.Contains(id), "ExecuteMso " + id);
        }

        f.A.Adjustments[1] = 0.2f;
        f.A.TextFrame.TextRange.Font.Name = "Arial";
        f.A.TextFrame.TextRange.Font.NameFarEast = "微软雅黑";
        f.A.TextFrame.TextRange.Font.Size = 18;
        f.A.TextFrame.TextRange.Font.Color.RGB = 0x112233;
        f.A.Fill.ForeColor.RGB = 0x445566;
        f.A.Fill.Transparency = 0.25f;
        f.A.Line.ForeColor.RGB = 0x778899;
        f.A.Line.Weight = 2.5f;
        f.A.Line.DashStyle = 3;

        f.B.LockAspectRatio = -1;
        f.App.Select(f.A, f.B);
        var originalHeight = f.B.Height;
        ShapeOperations.ApplyStyle(StylePart.Width); Equal(f.B.Width, 30, "style width"); Equal(f.B.Height, originalHeight, "style width keeps height"); Equal(f.B.LockAspectRatio, -1, "style width restores lock");
        var originalWidth = f.B.Width;
        ShapeOperations.ApplyStyle(StylePart.Height); Equal(f.B.Height, 20, "style height"); Equal(f.B.Width, originalWidth, "style height keeps width");
        ShapeOperations.ApplyStyle(StylePart.Position); Equal(f.B.Left, 10, "style position left"); Equal(f.B.Top, 10, "style position top");
        ShapeOperations.ApplyStyle(StylePart.Corner); Equal(f.B.Adjustments[1], 0.2f, "style corner radius", 0.001f);
        ShapeOperations.ApplyStyle(StylePart.Font); Equal(f.B.TextFrame.TextRange.Font.Name, "Arial", "style font name"); Equal(f.B.TextFrame.TextRange.Font.NameFarEast, "微软雅黑", "style font far east"); Equal(f.B.TextFrame.TextRange.Font.Size, 18, "style font size");
        ShapeOperations.ApplyStyle(StylePart.Fill); Equal(f.B.Fill.ForeColor.RGB, 0x445566, "style fill color"); Equal(f.B.Fill.Transparency, 0.25f, "style fill transparency");
        ShapeOperations.ApplyStyle(StylePart.Line); Equal(f.B.Line.ForeColor.RGB, 0x778899, "style line color"); Equal(f.B.Line.Weight, 2.5f, "style line weight"); Equal(f.B.Line.DashStyle, 3, "style line dash");

        f.App.Select(f.A); Equal(ShapeOperations.SelectionCount(), 1, "style selection count"); Equal(ShapeOperations.SingleSelectionKey(), "1:1", "style selection key"); True(ShapeOperations.CaptureStyle(), "capture style");
        f.C.Left = 90; f.C.Top = 70; f.App.Select(f.C); True(ShapeOperations.ApplyCapturedStyle(StylePart.Position), "apply captured style");
        Equal(f.C.Left, 10, "captured position left"); Equal(f.C.Top, 10, "captured position top");
    }

    private static void TestSnapTextAndMargins()
    {
        var f = NewFixture();
        f.A.Left = 40; f.A.Top = 20; f.A.Width = 10; f.A.Height = 10;
        f.B.Left = 20; f.B.Top = 22; f.B.Width = 15; f.B.Height = 5;
        f.C.Left = 60; f.C.Top = 22; f.C.Width = 10; f.C.Height = 5;
        f.App.Select(f.A); ShapeOperations.Snap(SnapDirection.Left); Equal(f.A.Left, 35, "snap left");
        f.A.Left = 40; ShapeOperations.Snap(SnapDirection.Right); Equal(f.A.Left, 50, "snap right");
        f.B.Left = 42; f.B.Top = 5; f.B.Width = 5; f.B.Height = 10; f.C.Left = 42; f.C.Top = 45; f.C.Width = 5; f.C.Height = 10;
        f.A.Left = 40; f.A.Top = 20; ShapeOperations.Snap(SnapDirection.Up); Equal(f.A.Top, 15, "snap up");
        f.A.Left = 40; f.A.Top = 20; ShapeOperations.Snap(SnapDirection.Down); Equal(f.A.Top, 35, "snap down");

        ShapeOperations.SetTextBoxMode(0); Equal(f.A.TextFrame2.AutoSize, 0, "text free mode");
        ShapeOperations.SetTextBoxMode(1); Equal(f.A.TextFrame2.AutoSize, 1, "text fit shape mode");
        ShapeOperations.SetTextBoxMode(2); Equal(f.A.TextFrame2.AutoSize, 2, "text shrink mode");
        ShapeOperations.SetWordWrap(true); Equal(f.A.TextFrame2.WordWrap, -1, "word wrap on");
        ShapeOperations.SetWordWrap(false); Equal(f.A.TextFrame2.WordWrap, 0, "word wrap off");
        ShapeOperations.SetMargins(0.25m, 0.5m, 0.13m, 0.2m);
        Equal(f.A.TextFrame.MarginLeft, 7.0866f, "margin left", 0.001f);
        Equal(f.A.TextFrame.MarginRight, 14.1732f, "margin right", 0.001f);
        Equal(f.A.TextFrame.MarginTop, 3.6850f, "margin top", 0.001f);
        Equal(f.A.TextFrame.MarginBottom, 5.6693f, "margin bottom", 0.001f);
    }

    private static void TestStyleBrushInteraction()
    {
        var f = NewFixture();
        f.A.Fill.ForeColor.RGB = 0x123456; f.B.Fill.ForeColor.RGB = 1; f.C.Fill.ForeColor.RGB = 2;
        f.App.Select(f.A);
        using (var pane = new DesignPane())
        {
            var fill = FindButton(pane, "仅刷填充：单击刷一次，双击连续刷");
            Invoke(pane, "ActivateStyleBrush", fill, StylePart.Fill, false);
            f.App.Select(f.B); Invoke(pane, "UpdateButtonStates");
            Equal(f.B.Fill.ForeColor.RGB, 0x123456, "one-shot fill brush");
            True(!(bool)fill.GetType().GetProperty("BrushActive").GetValue(fill), "one-shot brush exits");

            f.B.Fill.ForeColor.RGB = 1; f.C.Fill.ForeColor.RGB = 2; f.App.Select(f.A);
            Invoke(pane, "ActivateStyleBrush", fill, StylePart.Fill, false);
            Invoke(pane, "ActivateStyleBrush", fill, StylePart.Fill, true);
            f.App.Select(f.B); Invoke(pane, "UpdateButtonStates");
            f.App.Select(f.C); Invoke(pane, "UpdateButtonStates");
            Equal(f.B.Fill.ForeColor.RGB, 0x123456, "continuous fill first target");
            Equal(f.C.Fill.ForeColor.RGB, 0x123456, "continuous fill second target");
            True((bool)fill.GetType().GetProperty("BrushActive").GetValue(fill), "continuous brush stays active");
            f.App.Select();
            Invoke(pane, "UpdateButtonStates");
            Invoke(fill, "OnClick", EventArgs.Empty);
            f.C.Fill.ForeColor.RGB = 9;
            f.App.Select(f.A); Invoke(pane, "UpdateButtonStates");
            f.App.Select(f.B); f.B.Fill.ForeColor.RGB = 2; Invoke(pane, "UpdateButtonStates");
            Equal(f.B.Fill.ForeColor.RGB, 2, "click to exit without selection");
            f.App.Select(f.A);
            Invoke(pane, "ActivateStyleBrush", fill, StylePart.Fill, false);
            Invoke(pane, "ActivateStyleBrush", fill, StylePart.Fill, true);
            f.App.Select();
            Invoke(pane, "OnBrushKey", 0, (IntPtr)27, IntPtr.Zero);
            f.App.Select(f.C); Invoke(pane, "UpdateButtonStates");
            Equal(f.C.Fill.ForeColor.RGB, 9, "short Escape prevents accidental application");

            f.B.Fill.ForeColor.RGB = 1; f.App.Select(f.A);
            Invoke(pane, "ToggleSnapshotMode");
            f.App.Select(f.B); Invoke(pane, "ActivateStyleBrush", fill, StylePart.Fill, false);
            Equal(f.B.Fill.ForeColor.RGB, 0x123456, "snapshot fill brush");
            f.App.Select();
            Invoke(pane, "ToggleSnapshotMode");
            True(!(bool)typeof(DesignPane).GetField("_snapshotMode", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(pane), "snapshot exits without selection");
        }
    }

    private static void TestEditSafety()
    {
        var f = NewFixture();
        f.B.TextFrame.MarginRight = 11;
        f.C.TextFrame.MarginTop = 13;
        using (var pane = new DesignPane())
        {
            var box = (Control)typeof(DesignPane).GetField("_marginLeft", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(pane);
            var editor = box.Controls.OfType<TextBox>().Single();
            Invoke(box, "CommitEditor");
            editor.Text = "invalid"; editor.Modified = true;
            Invoke(box, "CommitEditor");
            Equal(f.App.UndoEntries, 0, "unchanged or invalid input does not edit selection");
            editor.Text = "1"; editor.Modified = true;
            Invoke(box, "CommitEditor");
            Invoke(box, "CommitEditor");
            Equal(f.App.UndoEntries, 1, "Enter followed by blur commits once");
            Equal(f.B.TextFrame.MarginLeft, 28.34646f, "left margin applied");
            Equal(f.B.TextFrame.MarginRight, 11, "preserves independent right margin");
            Equal(f.C.TextFrame.MarginTop, 13, "preserves independent top margin");
        }
        f.A.TextFrame.TextRange.Text = "A ";
        f.B.HasTextFrame = 0;
        f.C.TextFrame.TextRange.Text = "B";
        ShapeOperations.CombineText(false);
        Equal(f.A.TextFrame.TextRange.Text, "A B", "merge preserves spaces");
        True(f.App.Slide.Shapes.Items.Contains(f.B), "merge preserves mixed-in picture");
    }

    private static void TestImageOutputSize()
    {
        var size = SelectionImageExporter.OutputSize(144, 72, 300);
        Equal(size.Width, 600, "2 inch image at 300 DPI");
        Equal(size.Height, 300, "1 inch image at 300 DPI");
        Equal(SelectionImageExporter.OutputSize(144, 72, 600).Width, 1200, "600 DPI doubles resolution");
        Equal(SelectionImageExporter.OutputSize(144, 0, 300).Height, 1, "horizontal line minimum pixel");
        foreach (var input in new[] { new[] { 144, 72, 0 }, new[] { 144, 72, 2401 }, new[] { 0, 0, 300 }, new[] { 8000, 8000, 600 } })
        {
            var rejected = false;
            try { SelectionImageExporter.OutputSize(input[0], input[1], input[2]); }
            catch (InvalidOperationException) { rejected = true; }
            True(rejected, "unsafe image size rejected");
        }
        var dialogType = typeof(DesignPane).Assembly.GetType("LeanDesignTools.ImageExportDialog");
        using (var dialog = (Form)Activator.CreateInstance(dialogType,
            new object[] { new System.Drawing.SizeF(144, 72), "example.png", System.Drawing.SystemFonts.MessageBoxFont }))
        {
            var dpi = dialog.Controls.OfType<NumericUpDown>().Single();
            Equal((int)dpi.Value, 300, "default DPI");
            dpi.Value = 600;
            True(dialog.Controls.OfType<Label>().Any(x => x.Text.Contains("1200 × 600")), "DPI updates pixel preview");
            True(dialog.Controls.OfType<TextBox>().Single().Text == "example.png", "export path displayed");
        }
    }

    private static void TestPaneDisposal()
    {
        var f = NewFixture();
        f.App.Select(f.A);
        var pane = new DesignPane();
        var fields = BindingFlags.Instance | BindingFlags.NonPublic;
        var refresh = (Timer)typeof(DesignPane).GetField("_stateTimer", fields).GetValue(pane);
        var reset = (Timer)typeof(DesignPane).GetField("_resetScrollTimer", fields).GetValue(pane);
        var box = (Control)typeof(DesignPane).GetField("_objectWidth", fields).GetValue(pane);
        True(refresh.Enabled, "live pane refresh enabled");
        reset.Start();
        pane.Dispose();
        True(!refresh.Enabled && !reset.Enabled, "disposed pane stops both timers");
        True(box.IsDisposed, "pane releases child editor");
        f.App.Select();
        Invoke(pane, "UpdateButtonStates");
        box.GetType().GetProperty("Available").SetValue(box, false);
        box.GetType().GetProperty("Value").SetValue(box, 2m);
        Invoke(box, "CommitEditor");
        Application.DoEvents();
        pane.Dispose();
    }

    private static void TestSplitAndCombine()
    {
        var f = NewFixture();
        f.App.Select(f.A); f.A.TextFrame.TextRange.Text = "A\rB\vC";
        ShapeOperations.SplitText(true);
        var paragraphParts = f.App.Slide.Shapes.Items.Where(x => x.Id >= 100).ToList();
        Equal(paragraphParts.Count, 2, "paragraph split count");

        f = NewFixture(); f.App.Select(f.A); f.A.TextFrame.TextRange.Text = "AB\rC";
        ShapeOperations.SplitText(false);
        var lineParts = f.App.Slide.Shapes.Items.Where(x => x.Id >= 100).OrderBy(x => x.Top).ToList();
        Equal(lineParts.Count, 3, "character split count");
        f.App.Select(lineParts.ToArray()); ShapeOperations.CombineText(true);
        Equal(lineParts[0].TextFrame.TextRange.Text, "A\rB\rC", "combine with line breaks");

        f = NewFixture(); f.A.TextFrame.TextRange.Text = "A"; f.B.TextFrame.TextRange.Text = "B"; f.App.Select(f.A, f.B);
        ShapeOperations.CombineText(false); Equal(f.A.TextFrame.TextRange.Text, "AB", "combine characters");
        True(!f.App.Slide.Shapes.Items.Contains(f.B), "combine deletes remaining shapes");
    }

    private static void Equal(float actual, float expected, string name, float tolerance = 0.0001f)
    {
        if (Math.Abs(actual - expected) > tolerance) throw new Exception($"{name}: expected {expected}, got {actual}");
    }

    private static void Equal(int actual, int expected, string name) { if (actual != expected) throw new Exception($"{name}: expected {expected}, got {actual}"); }
    private static void Equal(string actual, string expected, string name) { if (actual != expected) throw new Exception($"{name}: expected '{expected}', got '{actual}'"); }
    private static void True(bool value, string name) { if (!value) throw new Exception(name + " failed"); }

    private static Button FindButton(Control root, string accessibleName)
    {
        foreach (Control child in root.Controls)
        {
            if (child is Button button && button.AccessibleName == accessibleName) return button;
            var nested = FindButton(child, accessibleName);
            if (nested != null) return nested;
        }
        return null;
    }

    private static object Invoke(object target, string name, params object[] args) =>
        target.GetType().GetMethod(name, BindingFlags.Instance | BindingFlags.NonPublic).Invoke(target, args);

    private sealed class Fixture
    {
        public readonly FakeApp App; public readonly FakeShape A; public readonly FakeShape B; public readonly FakeShape C;
        public Fixture(FakeApp app, FakeShape a, FakeShape b, FakeShape c) { App = app; A = a; B = b; C = c; }
    }
}

public sealed class FakeApp
{
    public FakeWindow ActiveWindow { get; } = new FakeWindow();
    public FakePresentation ActivePresentation { get; } = new FakePresentation();
    public FakeCommandBars CommandBars { get; } = new FakeCommandBars();
    public FakeSlide Slide => ActiveWindow.View.Slide;
    public FakeSelection Selection => ActiveWindow.Selection;
    public int UndoEntries { get; private set; }
    public void StartNewUndoEntry() { UndoEntries++; }
    public void Select(params FakeShape[] shapes) { ActiveWindow.Selection.ShapeRange = new FakeRange(shapes); }
}

public sealed class FakeWindow
{
    public FakeSelection Selection { get; } = new FakeSelection();
    public FakeView View { get; } = new FakeView();
}

public sealed class FakeSelection { public int Type { get; set; } = 2; public FakeRange ShapeRange { get; set; } = new FakeRange(); }
public sealed class FakeView { public FakeSlide Slide { get; } = new FakeSlide(); }
public sealed class FakePresentation { public FakePageSetup PageSetup { get; } = new FakePageSetup(); }
public sealed class FakePageSetup { public float SlideWidth { get; set; } = 100; public float SlideHeight { get; set; } = 80; }
public sealed class FakeCommandBars { public List<string> Executed { get; } = new List<string>(); public void ExecuteMso(string id) { Executed.Add(id); } }
public sealed class FakeSlide { public int SlideID { get; set; } = 1; public FakeShapes Shapes { get; } = new FakeShapes(); }

public sealed class FakeShapes
{
    private int _nextId = 100;
    public List<FakeShape> Items { get; } = new List<FakeShape>();
    public int Count => Items.Count;
    public bool SelectedAll { get; private set; }
    public FakeShape Add(FakeShape shape) { shape.Owner = this; Items.Add(shape); return shape; }
    public FakeShape AddClone(FakeShape source) { var clone = source.Clone(_nextId++); return Add(clone); }
    public FakeShape Item(int index) => Items[index - 1];
    public FakeRange Range(object _) => new FakeRange(Items.ToArray(), () => SelectedAll = true);
    public void Remove(FakeShape shape) { Items.Remove(shape); }
}

public sealed class FakeRange
{
    private readonly List<FakeShape> _items;
    private readonly Action _select;
    public FakeRange(params FakeShape[] items) : this(items, null) { }
    public FakeRange(FakeShape[] items, Action select) { _items = items.ToList(); _select = select; }
    public int Count => _items.Count;
    public bool GroupCalled { get; private set; }
    public bool UngroupCalled { get; private set; }
    public FakeShape Item(int index) => _items[index - 1];
    public object Group() { GroupCalled = true; return new object(); }
    public object Ungroup() { UngroupCalled = true; return new object(); }
    public void Select() { _select?.Invoke(); }
    public void ZOrder(int command) { foreach (var shape in _items) shape.ZOrder(command); }
}

public sealed class FakeShape
{
    private float _width;
    private float _height;
    public int Id { get; }
    public float Left { get; set; }
    public float Top { get; set; }
    public float Width { get => _width; set { if (LockAspectRatio != 0 && _width != 0) _height *= value / _width; _width = value; } }
    public float Height { get => _height; set { if (LockAspectRatio != 0 && _height != 0) _width *= value / _height; _height = value; } }
    public float Rotation { get; set; }
    public int LockAspectRatio { get; set; }
    public int Type { get; set; } = 1;
    public int AutoShapeType { get; set; } = 5;
    public int HasTextFrame { get; set; } = -1;
    public int LastFlip { get; private set; } = -1;
    public int LastZOrder { get; private set; } = -1;
    public FakeTextFrame TextFrame { get; } = new FakeTextFrame();
    public FakeTextFrame2 TextFrame2 { get; } = new FakeTextFrame2();
    public FakeAdjustments Adjustments { get; } = new FakeAdjustments();
    public FakeFill Fill { get; } = new FakeFill();
    public FakeLine Line { get; } = new FakeLine();
    public FakeShapes Owner { get; set; }
    public FakeShape(int id, float left, float top, float width, float height) { Id = id; Left = left; Top = top; _width = width; _height = height; }
    public void Flip(int command) { LastFlip = command; }
    public void ZOrder(int command) { LastZOrder = command; }
    public FakeRange Duplicate() => new FakeRange(Owner.AddClone(this));
    public void Delete() { Owner?.Remove(this); }
    public FakeShape Clone(int id)
    {
        var clone = new FakeShape(id, Left, Top, Width, Height) { Rotation = Rotation, HasTextFrame = HasTextFrame };
        clone.TextFrame.TextRange.Text = TextFrame.TextRange.Text;
        clone.TextFrame2.AutoSize = TextFrame2.AutoSize; clone.TextFrame2.WordWrap = TextFrame2.WordWrap;
        return clone;
    }
}

public sealed class FakeTextFrame
{
    public FakeTextRange TextRange { get; } = new FakeTextRange();
    public int AutoSize { get; set; }
    public float MarginLeft { get; set; }
    public float MarginRight { get; set; }
    public float MarginTop { get; set; }
    public float MarginBottom { get; set; }
}

public sealed class FakeTextFrame2 { public int AutoSize { get; set; } public int WordWrap { get; set; } }
public sealed class FakeTextRange
{
    public string Text { get; set; } = "";
    public FakeFont Font { get; } = new FakeFont();
    public FakeTextRange Characters(int start, int length) => this;
}

public sealed class FakeFont
{
    public string Name { get; set; } = "Calibri";
    public string NameFarEast { get; set; } = "等线";
    public float Size { get; set; } = 12;
    public int Bold { get; set; }
    public int Italic { get; set; }
    public FakeColor Color { get; } = new FakeColor();
}

public sealed class FakeColor
{
    public int RGB { get; set; }
    public int ObjectThemeColor { get; set; }
    public float TintAndShade { get; set; }
}

public sealed class FakeAdjustments
{
    private readonly Dictionary<int, float> _items = new Dictionary<int, float> { [1] = 0.1f };
    public int Count => _items.Count;
    public float this[int index] { get => _items[index]; set => _items[index] = value; }
}

public sealed class FakeFill
{
    public int Visible { get; set; } = -1;
    public int Type { get; set; } = 1;
    public FakeColor ForeColor { get; } = new FakeColor();
    public float Transparency { get; set; }
    public void Solid() { Type = 1; }
}

public sealed class FakeLine
{
    public int Visible { get; set; } = -1;
    public FakeColor ForeColor { get; } = new FakeColor();
    public float Weight { get; set; } = 1;
    public int DashStyle { get; set; } = 1;
    public float Transparency { get; set; }
}
