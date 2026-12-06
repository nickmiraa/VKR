param(
    [Parameter(Mandatory = $true)][string]$Docx,
    [Parameter(Mandatory = $true)][string]$Pdf,
    [string]$LayoutReport
)
$ErrorActionPreference = 'Stop'
$discard = 0
$app = New-Object -ComObject Word.Application
$app.Visible = $false
$app.DisplayAlerts = 0
$app.AutomationSecurity = 3
try {
    $document = $app.Documents.Open($Docx, $false, $false)
    try {
        $document.RemovePersonalInformation = $true
        $pages = -1
        for ($round = 0; $round -lt 6; $round++) {
            $document.Repaginate()
            [void]$document.Fields.Update()
            foreach ($toc in $document.TablesOfContents) { $toc.Update() }
            $document.Repaginate()
            $current = $document.ComputeStatistics(2)
            if ($current -eq $pages) { break }
            $pages = $current
        }
        foreach ($toc in $document.TablesOfContents) { $toc.UpdatePageNumbers() }
        [void]$document.Save()
        $document.ExportAsFixedFormat($Pdf, 17, $false, 0, 0, 1, 1, 0, $false, $false, 1, $true)
        if ($LayoutReport) {
            [ordered]@{
                word = $app.Version
                build = $app.Build
                pages = $document.ComputeStatistics(2)
                figures = $document.InlineShapes.Count
                formulas = $document.OMaths.Count
                toc = $document.TablesOfContents.Count
                tables = $document.Tables.Count
            } | ConvertTo-Json | Set-Content -LiteralPath $LayoutReport -Encoding UTF8
        }
        Write-Output ("Pages: " + $document.ComputeStatistics(2))
    } finally { $document.Close([ref]$discard) }
} finally { $app.Quit([ref]$discard) }
