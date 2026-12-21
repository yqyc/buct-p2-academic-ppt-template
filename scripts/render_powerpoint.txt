param(
    [Parameter(Mandatory=$true)][string]$InputPath,
    [Parameter(Mandatory=$true)][string]$PdfPath,
    [Parameter(Mandatory=$true)][string]$AuditPath,
    [Parameter(Mandatory=$true)][int]$ExpectedSlides
)

$ErrorActionPreference = 'Stop'
$app = $null
$presentation = $null
try {
    $app = New-Object -ComObject PowerPoint.Application
    $rendererVersion = 'unknown'
    $rendererBuild = 'unknown'
    try { $rendererVersion = $app.Version } catch {}
    try { $rendererBuild = $app.Build } catch {}
    $inputHash = (Get-FileHash -Algorithm SHA256 -LiteralPath $InputPath).Hash.ToLower()
    $app.DisplayAlerts = 1
    $presentation = $app.Presentations.Open($InputPath, -1, 0, -1)
    $slideReports = @()
    $overflow = @()
    $outside = @()
    for ($index = 1; $index -le $presentation.Slides.Count; $index++) {
        $slide = $presentation.Slides.Item($index)
        $noteText = ''
        try {
            foreach ($noteShape in $slide.NotesPage.Shapes) {
                if ($noteShape.Type -eq 14 -and $noteShape.PlaceholderFormat.Type -eq 2) {
                    $noteText = $noteShape.TextFrame.TextRange.Text
                }
            }
        } catch {}
        $shapeReports = @()
        foreach ($shape in $slide.Shapes) {
            $item = [ordered]@{name=$shape.Name; left=$shape.Left; top=$shape.Top; width=$shape.Width; height=$shape.Height}
            if ($shape.Left -lt -2 -or $shape.Top -lt -2 -or ($shape.Left + $shape.Width) -gt ($presentation.PageSetup.SlideWidth + 2) -or ($shape.Top + $shape.Height) -gt ($presentation.PageSetup.SlideHeight + 2)) {
                $outside += [ordered]@{slide=$index; shape=$shape.Name}
            }
            try {
                if ($shape.TextFrame2.HasText -eq -1) {
                    $range = $shape.TextFrame2.TextRange
                    $availableWidth = $shape.Width - $shape.TextFrame2.MarginLeft - $shape.TextFrame2.MarginRight
                    $availableHeight = $shape.Height - $shape.TextFrame2.MarginTop - $shape.TextFrame2.MarginBottom
                    $item.text = $range.Text
                    $item.bound_width = $range.BoundWidth
                    $item.bound_height = $range.BoundHeight
                    $item.font_size = $range.Font.Size
                    try { $item.font_name = $range.Font.Name } catch { $item.font_name = 'mixed-or-unavailable' }
                    try { $item.font_name_far_east = $range.Font.NameFarEast } catch { $item.font_name_far_east = 'mixed-or-unavailable' }
                    if ($range.BoundWidth -gt ($availableWidth + 2) -or $range.BoundHeight -gt ($availableHeight + 2)) {
                        $overflow += [ordered]@{slide=$index; shape=$shape.Name; bound_width=$range.BoundWidth; available_width=$availableWidth; bound_height=$range.BoundHeight; available_height=$availableHeight}
                    }
                }
            } catch {
                $item.text_check = 'unavailable'
            }
            $shapeReports += [pscustomobject]$item
        }
        $slideReports += [pscustomobject]@{index=$index; layout=$slide.CustomLayout.Name; master=$slide.Design.Name; notes=$noteText; shapes=$shapeReports}
    }
    $presentation.SaveAs($PdfPath, 32)
    $result = [ordered]@{
        status = $(if ($presentation.Slides.Count -eq $ExpectedSlides -and $overflow.Count -eq 0 -and $outside.Count -eq 0 -and (Test-Path -LiteralPath $PdfPath)) {'pass'} else {'fail'})
        status_scope = 'PowerPoint open, PDF export, text bounds, and shape bounds only; visual review remains required'
        renderer = 'Microsoft PowerPoint COM'
        renderer_version = $rendererVersion
        renderer_build = $rendererBuild
        operating_system = [System.Environment]::OSVersion.VersionString
        rendered_at_utc = [DateTime]::UtcNow.ToString('o')
        input_sha256 = $inputHash
        pdf_sha256 = $(if (Test-Path -LiteralPath $PdfPath) {(Get-FileHash -Algorithm SHA256 -LiteralPath $PdfPath).Hash.ToLower()} else {$null})
        open_mode = 'ReadOnly=true; Untitled=false; WithWindow=true'
        export_method = 'Presentation.SaveAs(PdfPath, 32) # ppSaveAsPDF'
        font_substitution_scope = 'Font names are recorded when COM exposes them; substitution and glyph quality still require visual inspection'
        visual_review_required = $true
        slide_count = $presentation.Slides.Count
        expected_slides = $ExpectedSlides
        pdf = $PdfPath
        overflow = $overflow
        outside_slide = $outside
        slides = $slideReports
    }
    [System.IO.File]::WriteAllText($AuditPath, ($result | ConvertTo-Json -Depth 7), [System.Text.UTF8Encoding]::new($false))
    $presentation.Close()
    $presentation = $null
    $app.Quit()
    $app = $null
    Write-Output (@{status=$result.status; slides=$result.slide_count; overflow=$overflow.Count; outside=$outside.Count; pdf=$PdfPath} | ConvertTo-Json -Compress)
    if ($result.status -ne 'pass') { exit 1 }
} finally {
    if ($null -ne $presentation) { try { $presentation.Close() } catch {} }
    if ($null -ne $app) { try { $app.Quit() } catch {} }
    if ($null -ne $presentation) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($presentation) }
    if ($null -ne $app) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
