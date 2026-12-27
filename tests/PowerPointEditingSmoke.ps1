param([string]$AssemblyPath = "$PSScriptRoot\..\src\LeanDesignTools\bin\Release\net48\LeanDesignTools.dll")
$ErrorActionPreference = 'Stop'
[void][Reflection.Assembly]::LoadFrom((Resolve-Path $AssemblyPath).Path)
$app = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
$binding = [Reflection.BindingFlags]'NonPublic,Static'
$field = [LeanDesignTools.DesignPane].GetField('PowerPoint', $binding)
$field.SetValue($null, $app)
$deck = $app.Presentations.Add()
try {
    $slide = $deck.Slides.Add(1, 12)
    $a = $slide.Shapes.AddShape(1, 40, 40, 144, 72)
    $b = $slide.Shapes.AddShape(1, 210, 100, 50, 40)
    $c = $slide.Shapes.AddShape(1, 320, 120, 80, 32)
    $b.LockAspectRatio = -1
    $a.Select()
    $b.Select(0)
    [LeanDesignTools.ShapeOperations]::MatchSize($true, $false)
    if ($b.Width -ne 144 -or $b.Height -ne 40 -or $b.LockAspectRatio -ne -1) { throw 'Locked width match failed' }
    [LeanDesignTools.ShapeOperations]::Align('Top')
    if ($b.Top -ne 40) { throw 'Top alignment failed' }
    [LeanDesignTools.ShapeOperations]::ZOrder(0)
    if ($a.ZOrderPosition -ne 2 -or $b.ZOrderPosition -ne 3) { throw 'Multi-shape order changed' }
    [LeanDesignTools.ShapeOperations]::ZOrder(1)
    if ($a.ZOrderPosition -ne 1 -or $b.ZOrderPosition -ne 2) { throw 'Multi-shape send to back failed' }
    Write-Output 'Locked width, alignment and multi-shape stacking passed.'
    $a.TextFrame.TextRange.Text = 'A '
    $b.TextFrame.TextRange.Text = 'B'
    $b.TextFrame.MarginRight = 11
    [LeanDesignTools.ShapeOperations]::SetMargins(1, $null, $null, $null)
    if ([Math]::Abs($b.TextFrame.MarginLeft - 28.34646) -gt 0.01 -or $b.TextFrame.MarginRight -ne 11) { throw 'Margin changed another side' }
    $c.Select(0)
    [LeanDesignTools.ShapeOperations]::CombineText($false)
    if ($slide.Shapes.Count -ne 2 -or $a.TextFrame.TextRange.Text -ne 'A B' -or $c.Width -ne 80) { throw 'Mixed text merge failed' }
    Write-Output 'Single-side margin and mixed text merge passed.'
    $a.Select()
    if (![LeanDesignTools.ShapeOperations]::CaptureStyle()) { throw 'Capture failed' }
    $other = $deck.Slides.Add(2, 12)
    $deck.Windows.Item(1).View.GotoSlide(2)
    $target = $other.Shapes.AddShape(1, 220, 230, 80, 32)
    $target.Select()
    if (![LeanDesignTools.ShapeOperations]::ApplyCapturedStyle('Position') -or $target.Left -ne $a.Left -or $target.Top -ne $a.Top) { throw 'Cross-slide position failed' }
    Write-Output 'Cross-slide position passed.'

    $image = (Resolve-Path "$PSScriptRoot\..\docs\images\layout.png").Path
    $picture = $other.Shapes.AddPicture($image, 0, -1, 40, 40, 100, 50)
    $picture.LockAspectRatio = 0
    $target.Select()
    $picture.Select(0)
    [LeanDesignTools.ShapeOperations]::MatchSize($true, $false)
    if ([Math]::Abs($picture.Width-80) -gt 0.02 -or [Math]::Abs($picture.Height-40) -gt 0.02 -or $picture.LockAspectRatio -ne 0) {
        throw "Unlocked picture width match failed: $($picture.Width) x $($picture.Height)"
    }
    $picture.LockAspectRatio = -1
    [LeanDesignTools.ShapeOperations]::MatchSize($false, $true)
    if ([Math]::Abs($picture.Height-32) -gt 0.02 -or [Math]::Abs($picture.Width-64) -gt 0.02 -or $picture.LockAspectRatio -ne -1) {
        throw "Locked picture height match failed: $($picture.Width) x $($picture.Height)"
    }
    $picture.Select()
    [LeanDesignTools.ShapeOperations]::SetDimensions(8, $null)
    if ([Math]::Abs($picture.Height * 2.54/72 - 4) -gt 0.01) { throw 'Width did not update height' }
    [LeanDesignTools.ShapeOperations]::SetDimensions($null, 3)
    if ([Math]::Abs($picture.Width * 2.54/72 - 6) -gt 0.01) { throw 'Height did not update width' }
    foreach ($horizontal in @($true,$false)) {
        [LeanDesignTools.ShapeOperations]::Stretch($horizontal)
        if ([Math]::Abs($picture.Width/$picture.Height-2) -gt 0.001) { throw 'Fill changed aspect ratio' }
        if ($horizontal -and ($picture.Left -ne 0 -or $picture.Width -ne $deck.PageSetup.SlideWidth)) { throw 'Horizontal fill failed' }
        if (!$horizontal -and ($picture.Top -ne 0 -or $picture.Height -ne $deck.PageSetup.SlideHeight)) { throw 'Vertical fill failed' }
    }
    $target.Select()
    $picture.Select(0)
    [LeanDesignTools.ShapeOperations]::MatchSize($true, $true)
    if ($picture.Width -ne 80 -or $picture.Height -ne 32 -or $picture.LockAspectRatio -ne -1) { throw 'Exact match failed' }
    Write-Output 'Picture scaling, centimeter input, horizontal and vertical fill, exact size and lock restoration passed.'
} finally {
    $field.SetValue($null, $null)
    $deck.Saved = -1
    $deck.Close()
}
