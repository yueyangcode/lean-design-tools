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
    $ranges = @($slide.Shapes.Range(@(1)), $slide.Shapes.Range(@(1, 2)))
    foreach ($index in @(0, 1)) {
        $range = $ranges[$index]
        $range.Select()
        $savedBefore = $probe.Saved
        $path = Join-Path $folder "selection-$index.png"
        [LeanDesignTools.SelectionImageExporter]::Export($range, $probe, $path, 2000)
        $img = [Drawing.Bitmap]::FromFile($path)
        try {
            if ($img.Width -ne 2000) { throw 'Incorrect output width' }
            if ($index -eq 0 -and [Math]::Abs($img.Height - 1000) -gt 2) { throw 'Incorrect single-object aspect ratio' }
            if ($index -eq 1 -and $img.GetPixel(0, $img.Height - 1).A -ne 0) { throw 'Lost transparent background' }
            Write-Output "selection-$index : $($img.Width)x$($img.Height) PNG"
        } finally { $img.Dispose() }
        if ($probe.Saved -ne $savedBefore -or $slide.Shapes.Count -ne 2 -or $a.Left -ne 40 -or $b.Left -ne 200) { throw 'Export changed the source presentation' }
    }
    $group = $slide.Shapes.Range(@(1, 2)).Group()
    $group.Rotation = 20
    $groupRange = $slide.Shapes.Range(@(1))
    $groupRange.Select()
    $savedBefore = $probe.Saved
    $path = Join-Path $folder 'group-rotated.png'
    [LeanDesignTools.SelectionImageExporter]::Export($groupRange, $probe, $path, 1600)
    $img = [Drawing.Image]::FromFile($path)
    try { if ($img.Width -ne 1600) { throw 'Incorrect grouped output width' }; Write-Output "rotated group : $($img.Width)x$($img.Height) PNG" }
    finally { $img.Dispose() }
    if ($probe.Saved -ne $savedBefore -or $slide.Shapes.Count -ne 1 -or $group.GroupItems.Count -ne 2 -or $group.Rotation -ne 20) { throw 'Export changed the group' }
    Write-Output "PowerPoint image export smoke tests passed. Images: $folder"
} finally {
    $probe.Saved = -1
    $probe.Close()
}
