# Word COM で docx を開き、目次を更新して保存し直す（罫線順序の正規化も兼ねる）＋PDF 出力
param(
    [Parameter(Mandatory = $true)][string]$Path,
    [string]$Pdf = ""
)
$ErrorActionPreference = 'Stop'
$full = (Resolve-Path $Path).Path
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
    $doc = $word.Documents.Open($full, $false, $false)
    # 目次・ページ番号などのフィールドを更新
    foreach ($toc in $doc.TablesOfContents) { $toc.Update() | Out-Null }
    $doc.Fields.Update() | Out-Null
    foreach ($sec in $doc.Sections) {
        foreach ($hf in $sec.Headers) { $hf.Range.Fields.Update() | Out-Null }
        foreach ($hf in $sec.Footers) { $hf.Range.Fields.Update() | Out-Null }
    }
    $doc.Repaginate()
    $doc.Save()
    if ($Pdf -ne "") {
        $pdfFull = [System.IO.Path]::GetFullPath((Join-Path (Get-Location) $Pdf))
        $doc.ExportAsFixedFormat($pdfFull, 17, $false, 0, 0, 0, 0, 0, $true, $true, 0, $true, $true, $false)
        Write-Output "pdf: $pdfFull"
    }
    Write-Output ("pages: " + $doc.ComputeStatistics(2))
    $doc.Close($false)
}
finally {
    $word.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
