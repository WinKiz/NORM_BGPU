param(
    [Parameter(Mandatory = $true)][string]$Source,
    [Parameter(Mandatory = $true)][string]$Output,
    [string]$Pdf
)
$ErrorActionPreference = 'Stop'

function Restore-Separator($Document, $Start, $Count) {
    for ($n = 0; $n -lt $Count; $n++) {
        $insert = $Document.Range($Start, $Start)
        $insert.InsertBefore([string][char]13)
        $restored = $insert.Paragraphs.Item(1)
        $restored.Style = 'GostSeparator'
        $restored.Format.KeepWithNext = -1
    }
}

function Fit-CoverCity($Document) {
    $city = $null
    foreach ($paragraph in $Document.Sections.Item(1).Range.Paragraphs) {
        if ($paragraph.Style.NameLocal -eq 'GostCoverCity') {
            $city = $paragraph
            break
        }
    }
    if ($null -eq $city) { return }
    $start = $city.Range.Start
    $Document.Repaginate()
    while ($Document.Range($start, $start).Information(3) -gt 1) {
        $before = $Document.Range($start - 1, $start - 1).Paragraphs.Item(1)
        if ($before.Style.NameLocal -ne 'GostCoverBottom') {
            throw 'The cover details are too long to fit on the title page.'
        }
        $start = $before.Range.Start
        $null = $before.Range.Delete()
        $Document.Repaginate()
    }
    for ($i = 0; $i -lt 30; $i++) {
        $gap = $Document.Range($start, $start)
        $gap.InsertBefore([string][char]13)
        $gap.Paragraphs.Item(1).Style = 'GostCoverBottom'
        $Document.Repaginate()
        $next = $start + 1
        if ($Document.Range($next, $next).Information(3) -gt 1) {
            $null = $Document.Range($start, $next).Delete()
            break
        }
        $start = $next
    }
}

function Remove-TopSeparators($Document) {
    # Work backwards so indices before the removed paragraphs remain stable.
    for ($i = $Document.Paragraphs.Count; $i -ge 2; $i--) {
        $paragraph = $Document.Paragraphs.Item($i)
        $styleName = $paragraph.Style.NameLocal
        if ($paragraph.OutlineLevel -gt 9 -and $styleName -notin @('GostFigure', 'GostTable', 'GostContinuation')) {
            continue
        }
        $j = $i - 1
        while ($j -ge 1 -and $Document.Paragraphs.Item($j).Style.NameLocal -eq 'GostSeparator') {
            $j--
        }
        if ($j -lt 1 -or $j -eq $i - 1) { continue }
        $anchor = $paragraph.Range.Duplicate
        $anchor.Collapse(1)
        $start = $Document.Paragraphs.Item($j + 1).Range.Start
        $before = $Document.Range($start - 1, $start - 1)
        if ($anchor.Information(3) -le $before.Information(3)) { continue }
        $gap = $Document.Range($start, $anchor.Start)
        $count = $i - $j - 1
        $null = $gap.Delete()
        $Document.Repaginate()
        if ($anchor.Information(3) -le $before.Information(3)) {
            Restore-Separator $Document $start $count
        } else {
            $bookmark = 'GostTopGap' + $count + '_' + [guid]::NewGuid().ToString('N').Substring(0, 20)
            $null = $Document.Bookmarks.Add($bookmark, $anchor)
        }
        $i = $j + 1
    }
}
$sourcePath = (Resolve-Path -LiteralPath $Source).Path
$outputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Output)
if ([IO.Path]::GetExtension($sourcePath) -ine '.docx' -or
    [IO.Path]::GetExtension($outputPath) -ine '.docx' -or (Test-Path -LiteralPath $outputPath)) {
    throw 'Use an existing DOCX source and a separate, new DOCX output path.'
}
$pdfPath = $null
if ($Pdf) {
    $pdfPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Pdf)
    if ([IO.Path]::GetExtension($pdfPath) -ine '.pdf' -or (Test-Path -LiteralPath $pdfPath)) {
        throw 'Use a new PDF path.'
    }
}
$word = New-Object -ComObject Word.Application
try {
    $word.AutomationSecurity = 3
    $word.DisplayAlerts = 0
    $doc = $word.Documents.Open($sourcePath, $false, $true)
    try {
        if ($doc.TablesOfContents.Count -ne 1) {
            throw 'Expected exactly one Word table of contents.'
        }
        $toc = $doc.TablesOfContents.Item(1)
        for ($i = $doc.Bookmarks.Count; $i -ge 1; $i--) {
            $bookmark = $doc.Bookmarks.Item($i)
            if ($bookmark.Name -match '^GostTopGap([12])_') {
                $count = [int]$Matches[1]
                $start = $bookmark.Range.Start
                $bookmark.Delete()
                Restore-Separator $doc $start $count
            }
        }
        for ($level = 1; $level -le 9; $level++) {
            $style = $doc.Styles.Item(-19 - $level)
            $style.Font.Name = 'Times New Roman'
            $style.Font.Size = 14
            $format = $style.ParagraphFormat
            $format.SpaceBefore = 0
            $format.SpaceAfter = 0
            $format.LineSpacingRule = 1
            $format.Alignment = 3
            $format.FirstLineIndent = 0
            $format.LeftIndent = $word.CentimetersToPoints(0.5 * ($level - 1))
            $format.RightIndent = 0
            $format.TabStops.ClearAll()
            $null = $format.TabStops.Add($word.CentimetersToPoints(16.5), 2, 1)
        }
        Fit-CoverCity $doc
        $toc.Update()
        $doc.Repaginate()
        Remove-TopSeparators $doc
        $toc.UpdatePageNumbers()
        $doc.Repaginate()
        $doc.SaveAs2($outputPath, 16)
        if ($pdfPath) { $doc.ExportAsFixedFormat($pdfPath, 17) }
    } finally {
        $doc.Close(0)
    }
} finally {
    $word.Quit()
}

