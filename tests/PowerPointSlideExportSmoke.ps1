param([string]$AssemblyPath = "$PSScriptRoot\..\src\LeanDesignTools\bin\Release\net48\LeanDesignTools.dll")
$ErrorActionPreference = 'Stop'
[void][Reflection.Assembly]::LoadFrom((Resolve-Path $AssemblyPath).Path)
$app = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
$folder = Join-Path $env:TEMP ('LeanDesignTools-pages-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($folder)
$path = Join-Path $folder 'pages.pptx'
$original = Join-Path $folder 'original.pptx'
$deck = $app.Presentations.Add()
try {
    $deck.PageSetup.SlideWidth = 800
    $deck.PageSetup.SlideHeight = 600
    foreach ($i in 1..4) {
        $slide = $deck.Slides.Add($i, 12)
        $shape = $slide.Shapes.AddShape(1, 20, 50, 220, 60)
        $shape.TextFrame.TextRange.Text = "Page $i"
        $slide.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text = "Notes $i"
        $null = $slide.TimeLine.MainSequence.AddEffect($shape, 1)
    }
    $deck.Slides.Item(3).SlideShowTransition.Hidden = -1
    $deck.SaveAs($original, 24)
    $originalHash = (Get-FileHash $original).Hash
    $deck.Slides.Item(3).Shapes.Item(1).TextFrame.TextRange.Text = 'Unsaved'
    $window = $deck.Windows.Item(1)
    foreach ($test in @('shape', '2', '3,1', '2,3,4', '1,2,3,4')) {
        if ($test -eq 'shape') {
            $window.View.GotoSlide(3)
            $deck.Slides.Item(3).Shapes.Item(1).Select()
            $expected = @(3)
        } else {
            # PowerPoint supports multi-selection in the thumbnails pane and slide sorter.
            if ($test -eq '1,2,3,4') { $window.ViewType = 7 }
            else { $window.Panes.Item(1).Activate() }
            $indexes = [int[]]$test.Split(',')
            $deck.Slides.Range($indexes).Select()
            $expected = @($indexes | Sort-Object)
        }
        $pages = [LeanDesignTools.SlideExporter]::SelectedPages($window)
        if (($pages -join ',') -ne ($expected -join ',')) { throw "Wrong selection for $test : $pages" }
        $saved = $deck.Saved
        $count = $app.Presentations.Count
        [LeanDesignTools.SlideExporter]::Export($deck, $pages, $path)
        if ($app.Presentations.Count -ne $count -or $deck.Slides.Count -ne 4 -or $saved -ne $deck.Saved) { throw 'Source state changed' }
        $result = $app.Presentations.Open($path, 0, 0, 0)
        try {
            if ($result.Slides.Count -ne $expected.Count -or $result.PageSetup.SlideWidth -ne 800 -or $result.PageSetup.SlideHeight -ne 600) { throw 'Wrong size or slide count' }
            for ($j=0; $j -lt $expected.Count; $j++) {
                $page = $expected[$j]
                $slide = $result.Slides.Item($j+1)
                $text = if ($page -eq 3) { 'Unsaved' } else { "Page $page" }
                if ($slide.Shapes.Item(1).TextFrame.TextRange.Text -ne $text) { throw "Page $page content or order" }
                if ($slide.NotesPage.Shapes.Placeholders.Item(2).TextFrame.TextRange.Text -ne "Notes $page") { throw 'Missing notes' }
                if ($slide.TimeLine.MainSequence.Count -ne 1) { throw 'Missing animation' }
                if ($slide.CustomLayout.Name -ne $deck.Slides.Item($page).CustomLayout.Name) { throw 'Changed layout' }
                if (($slide.SlideShowTransition.Hidden -ne 0) -ne ($page -eq 3)) { throw 'Hidden flag changed' }
                $slide.Shapes.Item(1).TextFrame.TextRange.Text = 'Edited'
                if ($slide.Shapes.Item(1).TextFrame.TextRange.Text -ne 'Edited') { throw 'Not editable' }
            }
        } finally { $result.Saved = -1; $result.Close() }
        Write-Output "$test -> $pages : passed"
    }
    $blocked = $false
    try { [LeanDesignTools.SlideExporter]::Export($deck, @(2), $original) }
    catch { $blocked = $true }
    if (!$blocked -or (Get-FileHash $original).Hash -ne $originalHash) { throw 'Source overwrite protection failed' }
    Write-Output 'Original file unchanged. PowerPoint slide export passed.'
} finally {
    $deck.Saved = -1
    $deck.Close()
}
