param(
    [Parameter(Mandatory = $true)][string]$Source,
    [Parameter(Mandatory = $true)][string]$Output,
    [string]$Pdf
)
$ErrorActionPreference = 'Stop'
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
        $toc.Update()
        $doc.Repaginate()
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

