$ErrorActionPreference = 'Stop'
$app = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')
$folder = Join-Path $env:TEMP ('LeanDesignTools-panes-' + [guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($folder)
$paneTitle = -join [char[]]@(0x8bbe, 0x8ba1, 0x5de5, 0x5177, 0x200b, 0x20, 0x5de5, 0x5177, 0x680f)
function Count-Panes($node) {
    $count = 0
    if ($node.role -eq 'toolbar' -and $node.name -eq $paneTitle) { $count++ }
    foreach ($child in $node.children) { $count += Count-Panes $child }
    return $count
}
function Assert-SinglePane($window, $label) {
    $window.Activate()
    $deadline = (Get-Date).AddSeconds(8)
    do {
        $windows = (agent-desktop list-windows --app POWERPNT.EXE | ConvertFrom-Json).data
        $native = @($windows | Where-Object { $_.title -eq "$($window.Caption) - PowerPoint" })
        if ($native.Count -ne 1) { throw "Cannot uniquely locate $label" }
        $snapshot = agent-desktop snapshot --window-id $native[0].id --timeout-ms 12000 | ConvertFrom-Json
        if (-not $snapshot.ok -or -not $snapshot.data.complete) { throw "Incomplete snapshot for $label" }
        $count = Count-Panes $snapshot.data.tree
        if ($count -eq 1) { Write-Output "$label : one task pane"; return }
        if ($count -gt 1) { throw "$label has $count task panes" }
        Start-Sleep -Milliseconds 100
    } while ((Get-Date) -lt $deadline)
    throw "$label has no task pane"
}
$a = $null
$b = $null
try {
    $a = $app.Presentations.Add()
    $null = $a.Slides.Add(1, 12)
    Assert-SinglePane $a.Windows.Item(1) 'new A'
    $a.SaveAs((Join-Path $folder 'A.pptx'), 24)
    $b = $app.Presentations.Add()
    $null = $b.Slides.Add(1, 12)
    Assert-SinglePane $b.Windows.Item(1) 'new B'
    Assert-SinglePane $a.Windows.Item(1) 'A after first save'
    $a.SaveAs((Join-Path $folder 'A-renamed.pptx'), 24)
    foreach ($cycle in 1..3) {
        Assert-SinglePane $b.Windows.Item(1) "B switch $cycle"
        Assert-SinglePane $a.Windows.Item(1) "renamed A switch $cycle"
    }
    $second = $a.NewWindow()
    Assert-SinglePane $second 'second view of A'
    Assert-SinglePane $a.Windows.Item(1) 'first view of A'
    $second.Close()
    Assert-SinglePane $a.Windows.Item(1) 'A after closing second view'
    $b.Close()
    $b = $null
    Assert-SinglePane $a.Windows.Item(1) 'A after closing B'
    Write-Output 'PowerPoint pane smoke tests passed.'
} finally {
    if ($b) { $b.Close() }
    if ($a) { $a.Close() }
}
