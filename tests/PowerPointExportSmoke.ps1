param([string]$AssemblyPath = "$PSScriptRoot\..\src\LeanDesignTools\bin\Release\net48\LeanDesignTools.dll")
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
[void][Reflection.Assembly]::LoadFrom((Resolve-Path $AssemblyPath).Path)
$app = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
$probe = $app.Presentations.Add()
$folder = Join-Path $env:TEMP ('LeanDesignTools-export-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($folder)
try {
    $slide = $probe.Slides.Add(1, 12)
    $a = $slide.Shapes.AddShape(1, 40, 40, 144, 72)
    $b = $slide.Shapes.AddShape(1, 200, 80, 72, 72)
    $a.Line.Visible = 0
    $b.Line.Visible = 0
    $a.Fill.ForeColor.RGB = 255
    $b.Fill.ForeColor.RGB = 16711680
    $probe.SaveAs((Join-Path $folder 'source.pptx'), 24)
    $ranges = @($slide.Shapes.Range(@(1)), $slide.Shapes.Range(@(1, 2)))
    foreach ($index in @(0, 1)) {
        $range = $ranges[$index]
        $range.Select()
        $savedBefore = $probe.Saved
        $path = Join-Path $folder "selection-$index.png"
        $bounds = [LeanDesignTools.SelectionImageExporter]::SelectionSize($range, $probe)
        $expected = [LeanDesignTools.SelectionImageExporter]::OutputSize($bounds.Width, $bounds.Height, 300)
        [LeanDesignTools.SelectionImageExporter]::Export($range, $probe, $path, 300)
        $img = [Drawing.Bitmap]::FromFile($path)
        try {
            if ($img.Width -ne $expected.Width -or $img.Height -ne $expected.Height) { throw 'Incorrect DPI output size' }
            if ($index -eq 0 -and ($img.Width -ne 600 -or $img.Height -ne 300)) { throw 'Incorrect physical-size conversion' }
            if ([Math]::Abs($img.HorizontalResolution - 300) -gt 0.1 -or [Math]::Abs($img.VerticalResolution - 300) -gt 0.1) { throw 'Missing PNG DPI metadata' }
            if ($index -eq 1 -and $img.GetPixel(0, $img.Height - 1).A -ne 0) { throw 'Lost transparent background' }
            Write-Output "selection-$index : $($img.Width)x$($img.Height) PNG at $($img.HorizontalResolution) DPI"
        } finally { $img.Dispose() }
        if ($probe.Saved -ne $savedBefore -or $slide.Shapes.Count -ne 2 -or $a.Left -ne 40 -or $b.Left -ne 200) { throw 'Export changed the source presentation' }
    }
    $group = $slide.Shapes.Range(@(1, 2)).Group()
    $group.Rotation = 20
    $groupRange = $slide.Shapes.Range(@(1))
    $groupRange.Select()
    $probe.Save()
    $savedBefore = $probe.Saved
    $path = Join-Path $folder 'group-rotated.png'
    $bounds = [LeanDesignTools.SelectionImageExporter]::SelectionSize($groupRange, $probe)
    $expected = [LeanDesignTools.SelectionImageExporter]::OutputSize($bounds.Width, $bounds.Height, 600)
    [LeanDesignTools.SelectionImageExporter]::Export($groupRange, $probe, $path, 600)
    $img = [Drawing.Image]::FromFile($path)
    try {
        if ($img.Width -ne $expected.Width -or $img.Height -ne $expected.Height -or [Math]::Abs($img.HorizontalResolution - 600) -gt 0.1) { throw 'Incorrect grouped DPI export' }
        Write-Output "rotated group : $($img.Width)x$($img.Height) PNG at $($img.HorizontalResolution) DPI"
    }
    finally { $img.Dispose() }
    if ($probe.Saved -ne $savedBefore -or $slide.Shapes.Count -ne 1 -or $group.GroupItems.Count -ne 2 -or $group.Rotation -ne 20) { throw 'Export changed the group' }
    Write-Output "PowerPoint image export smoke tests passed. Images: $folder"
} finally {
    $probe.Saved = -1
    $probe.Close()
}
